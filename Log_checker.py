# --- App version ---
# Users see "v2.6.0 (1)": the build number starts again at 1 for each version.
# Installed apps pick an update by one ever-growing number that the launcher
# reads from the first 200 kB of this file (the vX.Y.Z(N) marker below), so
# that number is MAJOR*100000 + MINOR*1000 + BUILD and must never go down.
# The marker must stay the only vX.Y.Z(N) text in this file.
APP_VERSION = "2.6.0"
APP_BUILD = 17
APP_UPDATE_MARKER = "v2.6.0(206017)"

import csv
import io
import json
import re
import subprocess
import threading
import time
import atexit
import requests
import html
import importlib.util
import importlib
from collections import deque
from flask import Flask, render_template_string, request, jsonify, Response
from flask_socketio import SocketIO
from flask_cors import CORS
from openpyxl import load_workbook
import os
import sys
import shutil
import logging
import sqlite3
import socket
import platform
import signal
import uuid
import plistlib
import tempfile
import zipfile
import glob
import shlex
import struct
import zlib
try:
    import webview
except Exception:
    webview = None
from pathlib import Path
from queue import Empty, Full, Queue

# Khởi tạo ứng dụng Flask và SocketIO
app = Flask(__name__)
CORS(app)
try:
    socketio = SocketIO(app, cors_allowed_origins="*", async_mode='threading')
except ValueError:
    # Fallback for environments where 'threading' isn't accepted
    socketio = SocketIO(app, cors_allowed_origins="*")

# --- CẤU HÌNH LOAD ADS (GOOGLE SHEET) ---
G_SHEET_URL = "https://script.google.com/macros/s/AKfycbyLMM9nLAjS9Zhwr4-J6ikjqBSpO7ZCNaNeHKTsfKltiIa0OniDBSrzjvqfvpg87Epl/exec"
# The spreadsheet that G_SHEET_URL records Load Ads into (Open Sheet button).
LOAD_ADS_SHEET_URL = "https://docs.google.com/spreadsheets/d/1nwem26A0bG1YIK5RG-ywGDGwvk_1TpD79MrTm2G5sz0/edit"
RECORD_SHEET_CONNECT_TIMEOUT_SEC = 3
RECORD_SHEET_READ_TIMEOUT_SEC = 8
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
SDK_CHECK_PRESETS_FILENAME = "sdk_check_presets.json"
SDK_CHECK_PRESETS_REMOTE_URLS = [
    "https://raw.githubusercontent.com/indiezvn/Eventchecker/main/sdk_check_presets.json",
    "https://github.com/indiezvn/Eventchecker/raw/main/sdk_check_presets.json",
    "https://raw.githubusercontent.com/trucbm/Eventchecker/main/sdk_check_presets.json",
    "https://github.com/trucbm/Eventchecker/raw/main/sdk_check_presets.json",
]
PACKAGE_LOG_PRESETS_FILENAME = "package_log_presets.json"
PACKAGE_LOG_PRESETS_REMOTE_URLS = [
    "https://raw.githubusercontent.com/indiezvn/Eventchecker/main/package_log_presets.json",
    "https://github.com/indiezvn/Eventchecker/raw/main/package_log_presets.json",
    "https://raw.githubusercontent.com/trucbm/Eventchecker/main/package_log_presets.json",
    "https://github.com/trucbm/Eventchecker/raw/main/package_log_presets.json",
]
# Device names every computer sees and edits: a Google Sheet behind this script.  Computers need
# no key or sign-in.  The file on Git is only the first list for a computer that cannot reach it.
SHARED_DEVICE_NAMES_FILENAME = "shared_device_names.json"
SHARED_DEVICE_NAMES_REMOTE_URLS = [
    "https://raw.githubusercontent.com/indiezvn/Eventchecker/main/shared_device_names.json",
    "https://github.com/indiezvn/Eventchecker/raw/main/shared_device_names.json",
    "https://raw.githubusercontent.com/trucbm/Eventchecker/main/shared_device_names.json",
    "https://github.com/trucbm/Eventchecker/raw/main/shared_device_names.json",
]
SHARED_DEVICE_NAMES_REFRESH_SECONDS = 600
SHARED_DEVICE_NAMES_SCRIPT_URL = os.environ.get("EVENTINSPECTOR_DEVICE_NAMES_SCRIPT_URL") or (
    "https://script.google.com/macros/s/AKfycbyCR7b48Xh5ZNqTLyPJ0zK0IR7HehaAA4Cd3M8dLBi-Ir2q3XAChw7SnJceDO2Mx_ey/exec")
SHARED_DEVICE_NAMES_SHEET_URL = "https://docs.google.com/spreadsheets/d/1tnLI6cJVyLAY73TKuSGKxObolkhr2Ot3fmvlXqICl8k/edit"
SHARED_DEVICE_NAMES_SCRIPT_TIMEOUT = 30


def _sanitize_sdk_check_presets(raw):
    if not isinstance(raw, dict):
        return {}
    presets = {}
    for name, preset in raw.items():
        if not isinstance(preset, dict):
            continue
        preset_name = str(name).strip()
        platform_name = str(preset.get("platform") or "android").strip().lower()
        lines = preset.get("lines")
        if not preset_name or platform_name not in {"android", "ios", "all"} or not isinstance(lines, list):
            continue
        clean_lines = [str(line).rstrip("\r") for line in lines if str(line).strip()]
        clean_preset = {
            "platform": platform_name,
            "lines": clean_lines,
        }
        bright = preset.get("bright")
        if isinstance(bright, dict):
            bright_version = str(bright.get("version") or "").strip()
            bright_identifiers = []
            seen_identifiers = set()
            raw_identifiers = bright.get("skadnetwork_identifiers")
            if isinstance(raw_identifiers, list):
                for value in raw_identifiers:
                    identifier = str(value or "").strip()
                    key = identifier.casefold()
                    if not identifier or key in seen_identifiers:
                        continue
                    seen_identifiers.add(key)
                    bright_identifiers.append(identifier)
            if bright_version or bright_identifiers:
                clean_preset["bright"] = {
                    "version": bright_version,
                    "skadnetwork_identifiers": bright_identifiers,
                }
        presets[preset_name] = clean_preset
    return presets


def _compare_bright_skad_preset(actual_version, actual_identifiers, preset_name="", preset=None):
    """Compare an IPA's BrightData version and app SKAdNetwork list to a preset."""
    bright = preset.get("bright") if isinstance(preset, dict) else None
    if not isinstance(bright, dict):
        return {
            "preset_name": str(preset_name or ""),
            "rows": [],
            "extra_identifiers": [],
            "expected_identifier_count": 0,
            "actual_identifier_count": 0,
            "passed_count": 0,
            "total_count": 0,
        }

    expected_version = str(bright.get("version") or "").strip()
    expected_identifiers = []
    expected_seen = set()
    for value in bright.get("skadnetwork_identifiers") or []:
        identifier = str(value or "").strip()
        key = identifier.casefold()
        if not identifier or key in expected_seen:
            continue
        expected_seen.add(key)
        expected_identifiers.append(identifier)

    actual_version = str(actual_version or "").strip()
    actual_values = []
    actual_seen = set()
    for value in actual_identifiers or []:
        identifier = str(value or "").strip()
        key = identifier.casefold()
        if not identifier or key in actual_seen:
            continue
        actual_seen.add(key)
        actual_values.append(identifier)

    rows = []
    if expected_version:
        # A preset "NOT FOUND" means the build must not contain BrightData.
        if actual_version.casefold() == "not found":
            actual_version = ""
        expected_none = expected_version.casefold() == "not found"
        version_status = "PASSED" if actual_version == ("" if expected_none else expected_version) else ("MISSING" if not actual_version else "FAILED")
        rows.append({
            "kind": "BrightData",
            "label": "BrightData",
            "actual": actual_version or "NOT FOUND",
            "expected": expected_version,
            "status": version_status,
        })

    for identifier in expected_identifiers:
        found = identifier.casefold() in actual_seen
        rows.append({
            "kind": "SKAdNetwork",
            "label": identifier,
            "actual": identifier if found else "NOT FOUND",
            "expected": identifier,
            "status": "PASSED" if found else "MISSING",
        })

    extras = [identifier for identifier in actual_values if identifier.casefold() not in expected_seen]
    passed_count = sum(1 for row in rows if row.get("status") == "PASSED")
    total_count = len(rows)
    # In the IPA but not in the preset: listed first, outside the PASSED count.
    rows = [{"kind": "SKAdNetwork", "label": identifier, "actual": identifier,
             "expected": "NOT IN PRESET", "status": "STRANGE"} for identifier in extras] + rows
    return {
        "preset_name": str(preset_name or ""),
        "rows": rows,
        "extra_identifiers": extras,
        "expected_identifier_count": len(expected_identifiers),
        "actual_identifier_count": len(actual_values),
        "passed_count": passed_count,
        "total_count": total_count,
    }


def _sdk_check_preset_file_candidates():
    candidates = []
    env_path = os.getenv("SDK_CHECK_PRESETS_PATH")
    if env_path:
        candidates.append(env_path)
    candidates.append(os.path.join(SCRIPT_DIR, SDK_CHECK_PRESETS_FILENAME))

    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        candidates.append(os.path.join(meipass, SDK_CHECK_PRESETS_FILENAME))
    if getattr(sys, "frozen", False):
        candidates.append(os.path.join(os.path.dirname(sys.executable), SDK_CHECK_PRESETS_FILENAME))
    return candidates


def _load_sdk_check_presets():
    for path in _sdk_check_preset_file_candidates():
        if not path or not os.path.exists(path):
            continue
        try:
            with open(path, "r", encoding="utf-8") as handle:
                presets = _sanitize_sdk_check_presets(json.load(handle))
            if presets:
                return presets
        except Exception as exc:
            logging.warning("Failed to load SDK check presets from %s: %s", path, exc)
    return {}


def _fetch_sdk_check_presets(force_remote=False):
    if os.getenv("SDK_CHECK_PRESETS_PATH") and not force_remote:
        local_presets = _load_sdk_check_presets()
        if local_presets:
            return local_presets, "local"

    cache_bust = time.time_ns()
    for base_url in SDK_CHECK_PRESETS_REMOTE_URLS:
        try:
            separator = "&" if "?" in base_url else "?"
            response = requests.get(
                f"{base_url}{separator}cache_bust={cache_bust}",
                headers={
                    "Accept": "application/json",
                    "Cache-Control": "no-cache, no-store, max-age=0",
                    "Pragma": "no-cache",
                    "Accept-Encoding": "identity",
                },
                timeout=8,
            )
            response.raise_for_status()
            presets = _sanitize_sdk_check_presets(response.json())
            if presets:
                # Git is the single source of truth.  Do not merge bundled or
                # stale local preset data into a live response.
                return presets, "github"
        except Exception as exc:
            logging.warning("Failed to fetch SDK check presets from %s: %s", base_url, exc)
    return _load_sdk_check_presets(), "local"


def _user_data_dir():
    configured = os.getenv("EVENTINSPECTOR_DATA_DIR", "").strip()
    if configured:
        return os.path.abspath(os.path.expandvars(os.path.expanduser(configured)))
    if os.name == "nt":
        base = os.getenv("LOCALAPPDATA") or os.path.expanduser("~")
        return os.path.join(base, "EventInspector")
    if sys.platform == "darwin":
        return os.path.join(os.path.expanduser("~/Library/Application Support"), "EventInspector")
    return os.path.join(os.path.expanduser("~"), ".eventinspector")


def _package_log_presets_file_candidates():
    """Return explicit development/offline fallback locations for Package Log data."""
    candidates = []
    env_path = os.getenv("PACKAGE_LOG_PRESETS_PATH")
    if env_path:
        candidates.append(env_path)

    update_dir = os.getenv("EVENTINSPECTOR_UPDATE_DIR")
    if update_dir:
        candidates.append(os.path.join(update_dir, PACKAGE_LOG_PRESETS_FILENAME))

    # These locations are fallback/override paths only.  Normal app startup
    # fetches the live catalog from Git before consulting them.
    candidates.append(os.path.join(_user_data_dir(), PACKAGE_LOG_PRESETS_FILENAME))
    candidates.append(os.path.join(SCRIPT_DIR, PACKAGE_LOG_PRESETS_FILENAME))

    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        candidates.append(os.path.join(meipass, PACKAGE_LOG_PRESETS_FILENAME))
    if getattr(sys, "frozen", False):
        exe_dir = os.path.dirname(sys.executable)
        candidates.append(os.path.join(exe_dir, PACKAGE_LOG_PRESETS_FILENAME))
        if sys.platform == "darwin":
            resources_dir = os.path.abspath(os.path.join(exe_dir, "..", "Resources"))
            candidates.append(os.path.join(resources_dir, PACKAGE_LOG_PRESETS_FILENAME))

    unique = []
    seen = set()
    for path in candidates:
        path = os.path.abspath(os.path.expanduser(str(path))) if path else ""
        if path and path not in seen:
            seen.add(path)
            unique.append(path)
    return unique


def _package_log_platform_value(entry, platform_name, code):
    raw_value = entry.get(platform_name)
    if raw_value is None:
        raw_value = entry.get(f"{platform_name}_value")
    if raw_value is None:
        raw_value = entry.get(f"{platform_name}_id")

    label = entry.get(f"{platform_name}_label")
    if isinstance(raw_value, dict):
        label = raw_value.get("label") or raw_value.get("name") or label
        raw_value = raw_value.get("id") or raw_value.get("value") or raw_value.get("package") or raw_value.get("bundle")

    identifier = str(raw_value or "").strip()
    if not identifier:
        return None
    label = str(label or "").strip() or (f"{code} - {identifier}" if code else identifier)
    return {"id": identifier, "label": label}


def _sanitize_package_log_presets(raw):
    if isinstance(raw, dict):
        projects = raw.get("projects")
    else:
        projects = raw
    if not isinstance(projects, list):
        return []

    presets = []
    seen = set()
    for project in projects:
        if not isinstance(project, dict):
            continue
        code = str(project.get("code") or project.get("key") or project.get("name") or "").strip()
        clean = {"code": code}
        for platform_name in ("android", "ios"):
            platform_value = _package_log_platform_value(project, platform_name, code)
            if not platform_value:
                continue
            identity = (platform_name, platform_value["id"].casefold())
            if identity in seen:
                continue
            seen.add(identity)
            clean[platform_name] = platform_value
        if len(clean) > 1:
            presets.append(clean)
    return presets


def _load_package_log_presets():
    for path in _package_log_presets_file_candidates():
        if not os.path.isfile(path):
            continue
        try:
            with open(path, "r", encoding="utf-8") as handle:
                presets = _sanitize_package_log_presets(json.load(handle))
            if presets:
                return presets
        except Exception as exc:
            logging.warning("Failed to load Package Log presets from %s: %s", path, exc)
    return []


def _fetch_package_log_presets(force_remote=False):
    local_presets = _load_package_log_presets()
    if os.getenv("PACKAGE_LOG_PRESETS_PATH") and not force_remote and local_presets:
        return local_presets, "local"

    cache_bust = time.time_ns()
    for base_url in PACKAGE_LOG_PRESETS_REMOTE_URLS:
        try:
            separator = "&" if "?" in base_url else "?"
            response = requests.get(
                f"{base_url}{separator}cache_bust={cache_bust}",
                headers={
                    "Accept": "application/json",
                    "Cache-Control": "no-cache, no-store, max-age=0",
                    "Pragma": "no-cache",
                    "Accept-Encoding": "identity",
                },
                timeout=8,
            )
            response.raise_for_status()
            presets = _sanitize_package_log_presets(response.json())
            if presets:
                return presets, "github"
        except Exception as exc:
            logging.warning("Failed to fetch Package Log presets from %s: %s", base_url, exc)
    return local_presets, "offline"

def _resolve_default_params_path():
    env_path = os.getenv("DEFAULT_PARAMS_XLSX_PATH")
    if env_path and os.path.exists(env_path):
        return env_path

    filename = "Default event + Default Params.xlsx"

    update_dir = os.getenv("EVENTINSPECTOR_UPDATE_DIR")
    if update_dir:
        upd = os.path.join(update_dir, filename)
        if os.path.exists(upd):
            return upd

    candidates = []

    # 1) Project folder (dev)
    candidates.append(os.path.join(SCRIPT_DIR, filename))

    # 2) Installed app folder (packaged)
    if getattr(sys, "frozen", False):
        exe_dir = os.path.dirname(sys.executable)
        candidates.append(os.path.join(exe_dir, filename))

        # macOS: Resources folder inside .app bundle
        if sys.platform == "darwin":
            resources_dir = os.path.abspath(os.path.join(exe_dir, "..", "Resources"))
            candidates.append(os.path.join(resources_dir, filename))

        candidates.append(os.path.join(_user_data_dir(), "profiles", filename))

    # 3) PyInstaller temp bundle path
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        candidates.append(os.path.join(meipass, filename))

    # 4) Common user locations
    candidates.extend([
        os.path.join(os.path.expanduser("~/Downloads"), filename),
        os.path.join(os.path.expanduser("~/Documents"), filename),
    ])

    for p in candidates:
        if p and os.path.exists(p):
            return p

    return candidates[0]

DEFAULT_PARAMS_XLSX = _resolve_default_params_path()
DEFAULT_PARAM_FILL = "FFFCE5CD"
# Keep the full provider order here so the two temporarily hidden providers
# can be restored without changing the parser or table layout again.
DEFAULT_AD_EVENT_PROVIDER_ORDER = ("ironsource", "max", "cloudx", "ascendx")
DEFAULT_AD_EVENT_HIDDEN_PROVIDERS = frozenset({"cloudx", "ascendx"})
DEFAULT_AD_EVENT_PROVIDERS = tuple(
    provider
    for provider in DEFAULT_AD_EVENT_PROVIDER_ORDER
    if provider not in DEFAULT_AD_EVENT_HIDDEN_PROVIDERS
)
DEFAULT_AD_EVENT_PROVIDER_LABELS = {
    "ironsource": "Ironsource",
    "max": "MAX",
    "cloudx": "Cloudx",
    "ascendx": "Ascendx",
}
DEFAULT_AD_EVENT_FORMATS = ("interstitial", "rewarded", "banner", "mrec")
DEFAULT_AD_EVENT_FORMAT_LABELS = {
    "interstitial": "Interstitial",
    "rewarded": "Rewarded",
    "banner": "Banner",
    "mrec": "MREC",
}
DEFAULT_AD_EVENT_PARAM_KEYS = {"ad_platform", "ad_format"}
DEFAULT_AD_EVENT_SIMPLE_CATEGORIES = ("audioads", "inplayads")
DEFAULT_AD_EVENT_SIMPLE_CATEGORY_LABELS = {
    "audioads": "AudioAds",
    "inplayads": "InplayAds",
}
DEFAULT_AD_EVENT_SIMPLE_PROVIDERS = {
    "audioads": ("odeeo", "audiomob"),
    "inplayads": ("adverty", "gadsme"),
}
DEFAULT_AD_EVENT_SIMPLE_PROVIDER_LABELS = {
    "odeeo": "Odeeo",
    "audiomob": "Audiomob",
    "adverty": "Adverty",
    "gadsme": "Gadsme",
}
REMOTE_UPDATE_CONFIG_FILENAME = "remote_update_config_v250.json"
# Repository moved to the company organization (indiezvn); the old trucbm
# URLs stay as fallbacks (GitHub redirects them).
DEFAULT_REMOTE_MANIFEST_URL = "https://raw.githubusercontent.com/indiezvn/Eventchecker/main/Updates_2_5/remote_manifest.json"
DEFAULT_REMOTE_MANIFEST_URLS = [
    "https://raw.githubusercontent.com/indiezvn/Eventchecker/main/Updates_2_5/remote_manifest.json",
    "https://github.com/indiezvn/Eventchecker/raw/main/Updates_2_5/remote_manifest.json",
    "https://raw.githubusercontent.com/trucbm/Eventchecker/main/Updates_2_5/remote_manifest.json",
    "https://github.com/trucbm/Eventchecker/raw/main/Updates_2_5/remote_manifest.json",
    "https://cdn.jsdelivr.net/gh/indiezvn/Eventchecker@main/Updates_2_5/remote_manifest.json",
    "https://cdn.jsdelivr.net/gh/trucbm/Eventchecker@main/Updates_2_5/remote_manifest.json",
]
APP_AUDIT_CONFIG_FILENAME = "app_audit_config.json"
DEFAULT_AUDIT_WEBHOOK_URL = "https://script.google.com/macros/s/AKfycbzKzf7KAJvy3gu1vfaQ7wHR0tk2mzR_UapoVIfjjjO-aFG2NHKmJQKYLvfsBwgi7heY/exec"
DEFAULT_AUDIT_SHEET_NAME = "AppOpenAudit"
DEFAULT_AUDIT_TIMEOUT_SEC = 5
DEFAULT_PUBLIC_IP_URLS = [
    "https://api.ipify.org?format=json",
    "https://ifconfig.me/all.json",
]


def _runtime_app_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return SCRIPT_DIR


def _resolve_profiles_dir():
    base_dir = _user_data_dir() if getattr(sys, "frozen", False) else SCRIPT_DIR
    profiles_dir = os.path.join(base_dir, "profiles")
    try:
        os.makedirs(profiles_dir, exist_ok=True)

        # Migrate editable profiles from older bundles without writing back to
        # the signed .app directory.
        if getattr(sys, "frozen", False):
            legacy_dir = os.path.join(_runtime_app_dir(), "profiles")
            if os.path.isdir(legacy_dir) and os.path.abspath(legacy_dir) != os.path.abspath(profiles_dir):
                for legacy_file in Path(legacy_dir).glob("*.xlsx"):
                    target = os.path.join(profiles_dir, legacy_file.name)
                    if not os.path.exists(target):
                        try:
                            shutil.copyfile(legacy_file, target)
                        except Exception:
                            pass
        return profiles_dir
    except Exception:
        fallback = os.path.join(_user_data_dir(), "profiles")
        os.makedirs(fallback, exist_ok=True)
        return fallback


PROFILE_DIR = _resolve_profiles_dir()
active_profile_name = None
active_profile_path = None
active_profile_game_name = ""
profile_revision = 0


def _app_audit_config_path():
    return os.path.join(_user_data_dir(), APP_AUDIT_CONFIG_FILENAME)


def _machine_id_path():
    return os.path.join(_user_data_dir(), "machine_id.txt")


def _ensure_machine_id():
    path = _machine_id_path()
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                value = f.read().strip()
            if value:
                return value
        except Exception:
            pass
    value = str(uuid.uuid4())
    os.makedirs(_user_data_dir(), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        f.write(value)
    return value


def _ensure_app_audit_config_template():
    os.makedirs(_user_data_dir(), exist_ok=True)
    path = _app_audit_config_path()
    data = {}
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
        except Exception:
            data = {}
    data.setdefault("enabled", True)
    data.setdefault("webhook_url", DEFAULT_AUDIT_WEBHOOK_URL)
    data.setdefault("sheet_name", DEFAULT_AUDIT_SHEET_NAME)
    data.setdefault("timeout_sec", DEFAULT_AUDIT_TIMEOUT_SEC)
    data.setdefault("public_ip_urls", DEFAULT_PUBLIC_IP_URLS)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2)
    return path


def _load_app_audit_config():
    _ensure_app_audit_config_template()
    data = {}
    try:
        with open(_app_audit_config_path(), "r", encoding="utf-8") as f:
            data = json.load(f)
    except Exception:
        data = {}
    env_webhook = (os.getenv("EVENTINSPECTOR_AUDIT_WEBHOOK_URL") or "").strip()
    env_sheet_name = (os.getenv("EVENTINSPECTOR_AUDIT_SHEET_NAME") or "").strip()
    data["enabled"] = bool(data.get("enabled", True))
    data["webhook_url"] = env_webhook or str(data.get("webhook_url") or DEFAULT_AUDIT_WEBHOOK_URL).strip()
    data["sheet_name"] = env_sheet_name or str(data.get("sheet_name") or DEFAULT_AUDIT_SHEET_NAME).strip()
    try:
        data["timeout_sec"] = float(data.get("timeout_sec", DEFAULT_AUDIT_TIMEOUT_SEC))
    except Exception:
        data["timeout_sec"] = DEFAULT_AUDIT_TIMEOUT_SEC
    urls = data.get("public_ip_urls") or DEFAULT_PUBLIC_IP_URLS
    data["public_ip_urls"] = [str(url).strip() for url in urls if str(url).strip()]
    if not data["public_ip_urls"]:
        data["public_ip_urls"] = list(DEFAULT_PUBLIC_IP_URLS)
    return data


def _detect_public_ip(urls, timeout_sec):
    session = requests.Session()
    last_error = ""
    for url in urls:
        try:
            response = session.get(url, timeout=timeout_sec)
            response.raise_for_status()
            content_type = response.headers.get("content-type", "").lower()
            if "json" in content_type:
                payload = response.json()
                for key in ("ip", "IP", "address"):
                    value = payload.get(key)
                    if value:
                        return str(value).strip(), ""
            text = response.text.strip()
            if text:
                return text, ""
        except Exception as exc:
            last_error = str(exc)
            continue
    return "", last_error or "ip_lookup_failed"


def _current_app_build():
    try:
        with open(__file__, "r", encoding="utf-8", errors="ignore") as f:
            data = f.read(300000)
        matches = re.findall(r"v\d+\.\d+\.\d+\((\d+)\)", data)
        if matches:
            return max(int(item) for item in matches)
    except Exception:
        pass
    return None


def _record_app_open_audit_once():
    try:
        cfg = _load_app_audit_config()
        if not cfg.get("enabled", True):
            logging.info("App-open audit disabled by config")
            return
        webhook_url = str(cfg.get("webhook_url") or "").strip()
        now = time.time()
        public_ip, public_ip_error = _detect_public_ip(
            cfg.get("public_ip_urls") or DEFAULT_PUBLIC_IP_URLS,
            cfg.get("timeout_sec", DEFAULT_AUDIT_TIMEOUT_SEC),
        )
        payload = {
            "action": "app_open_audit",
            "sheet_name": cfg.get("sheet_name") or DEFAULT_AUDIT_SHEET_NAME,
            "opened_at": time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(now)),
            "opened_at_unix": int(now),
            "public_ip": public_ip or "unavailable",
            "public_ip_error": public_ip_error,
            "hostname": socket.gethostname(),
            "machine_id": _ensure_machine_id(),
            "os_name": platform.system(),
            "os_version": platform.platform(),
            "app_build": _current_app_build(),
            "app_version": f"{APP_VERSION} ({APP_BUILD})",
        }
        if not webhook_url:
            logging.info("App-open audit payload prepared locally without webhook: %s", json.dumps(payload, ensure_ascii=False))
            return
        requests.post(webhook_url, json=payload, timeout=cfg.get("timeout_sec", DEFAULT_AUDIT_TIMEOUT_SEC))
        logging.info("App-open audit sent successfully: %s", json.dumps(payload, ensure_ascii=False))
    except Exception:
        logging.exception("App-open audit failed")


def _package_history_dir():
    history_dir = os.path.join(_user_data_dir(), "package_log_history")
    try:
        os.makedirs(history_dir, exist_ok=True)
        legacy_db = os.path.join(_runtime_app_dir(), "package_log_history", "package_logs.sqlite3")
        target_db = os.path.join(history_dir, "package_logs.sqlite3")
        if os.path.exists(legacy_db) and not os.path.exists(target_db):
            try:
                shutil.copyfile(legacy_db, target_db)
            except Exception:
                pass
        test_file = os.path.join(history_dir, ".write_test")
        with open(test_file, "w", encoding="utf-8") as f:
            f.write("ok")
        os.remove(test_file)
        return history_dir
    except Exception:
        fallback = os.path.join(tempfile.gettempdir(), "EventInspector", "package_log_history")
        os.makedirs(fallback, exist_ok=True)
        return fallback


PACKAGE_LOG_DB_PATH = os.path.join(_package_history_dir(), "package_logs.sqlite3")


def _normalize_remote_update_config():
    try:
        user_dir = _user_data_dir()
        os.makedirs(user_dir, exist_ok=True)
        cfg_path = os.path.join(user_dir, REMOTE_UPDATE_CONFIG_FILENAME)
        cfg = {}
        if os.path.exists(cfg_path):
            try:
                with open(cfg_path, "r", encoding="utf-8") as f:
                    cfg = json.load(f)
            except Exception:
                cfg = {}
        cfg["enabled"] = True
        cfg["manifest_url"] = DEFAULT_REMOTE_MANIFEST_URL
        cfg["manifest_urls"] = DEFAULT_REMOTE_MANIFEST_URLS
        cfg["timeout_sec"] = 120
        cfg["min_interval_sec"] = 0
        with open(cfg_path, "w", encoding="utf-8") as f:
            json.dump(cfg, f, indent=2)
    except Exception as e:
        print(f"WARNING: Failed to normalize updater config: {e}")


def _load_remote_update_module():
    candidates = []
    update_dir = os.getenv("EVENTINSPECTOR_UPDATE_DIR")
    if update_dir:
        candidates.append(os.path.join(update_dir, "remote_update.py"))
    candidates.append(os.path.join(SCRIPT_DIR, "remote_update.py"))

    for idx, path in enumerate(candidates):
        if not path or not os.path.exists(path):
            continue
        try:
            spec = importlib.util.spec_from_file_location(f"eventinspector_remote_update_{idx}", path)
            if spec and spec.loader:
                module = importlib.util.module_from_spec(spec)
                spec.loader.exec_module(module)
                return module
        except Exception:
            continue

    import remote_update
    return remote_update


SERVICES_CHECKER_DEFAULT_PORT = 5010
SERVICES_CHECKER_EXTERNAL_URL_DEFAULT = "http://127.0.0.1:5000"
SERVICES_CHECKER_APP_RELATIVE_PATH = os.path.join(
    "Shared drives",
    "IndieZ - Tester",
    "Automation & Tools",
    "Checker",
    "Services checker",
    "app.py",
)
SERVICES_CHECKER_KEYSTORE_FILENAME = "my-key.keystore"
SERVICES_CHECKER_EXTERNAL_ENV = "EVENTINSPECTOR_ALLOW_EXTERNAL_SERVICES_CHECKER"
_services_checker_lock = threading.Lock()
_services_checker_state = {
    "module": None,
    "thread": None,
    "port": None,
    "url": None,
    "process": None,
    "source": "",
    "error": "",
}


def _services_checker_external_sources_enabled():
    """Keep Drive/launcher hosts opt-in after the bundled migration."""
    return os.getenv(SERVICES_CHECKER_EXTERNAL_ENV, "").strip().lower() in {
        "1",
        "true",
        "yes",
        "on",
    }


def _services_checker_drive_app_candidates():
    """Find the shared Services Checker app.py before using the bundled copy.

    The shared app owns the matching keystore and bundletool files.  Keep this
    lookup here as a second line of defence in case a launcher is unavailable
    on a portable client.
    """
    candidates = []
    configured = os.getenv("EVENTINSPECTOR_SERVICES_APP_PATH", "").strip()
    if configured:
        candidates.append(os.path.expandvars(os.path.expanduser(configured)))

    if os.name == "nt":
        roots = [
            os.getenv("GOOGLE_DRIVE_ROOT", ""),
            os.getenv("GOOGLE_DRIVE_MOUNT", ""),
            os.getenv("GDRIVE_ROOT", ""),
        ]
        roots.extend(f"{letter}:\\" for letter in "CDEFGHIJKLMNOPQRSTUVWXYZ")
        profile = os.path.expanduser("~")
        roots.extend([
            os.path.join(profile, "Google Drive"),
            os.path.join(profile, "GoogleDrive"),
        ])
        for root in roots:
            if not root:
                continue
            candidates.append(os.path.join(root, SERVICES_CHECKER_APP_RELATIVE_PATH))
            candidates.append(os.path.join(root, "Google Drive", SERVICES_CHECKER_APP_RELATIVE_PATH))
    else:
        cloud_roots = glob.glob(os.path.expanduser("~/Library/CloudStorage/GoogleDrive-*"))
        cloud_roots.extend([
            os.path.expanduser("~/Google Drive"),
            os.path.expanduser("~/GoogleDrive"),
        ])
        for root in cloud_roots:
            candidates.append(os.path.join(root, SERVICES_CHECKER_APP_RELATIVE_PATH))

    seen = set()
    return [
        path for path in candidates
        if path and path not in seen and not seen.add(path) and os.path.isfile(path)
    ]


def _services_checker_launcher_is_drive_aware(path):
    """Return whether a saved launcher resolves the shared Drive app."""
    try:
        with open(path, "r", encoding="utf-8", errors="ignore") as handle:
            source = handle.read(128 * 1024)
        return (
            "Shared drives" in source
            and "IndieZ - Tester" in source
            and "Services checker" in source
            and "app.py" in source
        )
    except (OSError, UnicodeError):
        return False


def _services_checker_file_candidates():
    candidates = []
    update_dir = os.getenv("EVENTINSPECTOR_UPDATE_DIR")
    if update_dir:
        candidates.append(os.path.join(update_dir, "services_checker", "app.py"))

    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        candidates.append(os.path.join(meipass, "services_checker", "app.py"))
    candidates.append(os.path.join(SCRIPT_DIR, "services_checker", "app.py"))
    if getattr(sys, "frozen", False):
        candidates.append(os.path.join(os.path.dirname(sys.executable), "services_checker", "app.py"))

    if _services_checker_external_sources_enabled():
        candidates.extend(_services_checker_drive_app_candidates())

    seen = set()
    return [path for path in candidates if path and not (path in seen or seen.add(path))]


def _services_checker_command_candidates():
    if not _services_checker_external_sources_enabled():
        return []

    candidates = []
    configured = os.getenv("EVENTINSPECTOR_SERVICES_COMMAND", "").strip()
    if configured:
        candidates.append(os.path.expanduser(configured))
    if os.name == "nt":
        candidates.extend([
            os.path.expanduser("~/Desktop/Androidchecker.cmd"),
            os.path.expanduser("~/Downloads/Androidchecker.cmd"),
        ])
    else:
        candidates.append(os.path.expanduser("~/Desktop/AndroidTool.command"))

    # A previously imported host may be stale and still launch the bundled
    # checker. Prefer the current Drive-aware launchers; keep a saved host as
    # a fallback only when it also points at the shared app.py.
    saved_host = _services_checker_saved_host_path()
    if os.path.isfile(saved_host) and (
        _services_checker_launcher_is_drive_aware(saved_host)
        or not _services_checker_drive_app_candidates()
    ):
        candidates.append(saved_host)

    seen = set()
    return [path for path in candidates if path and not (path in seen or seen.add(path))]


def _services_checker_saved_host_path():
    filename = "Androidchecker.cmd" if os.name == "nt" else "AndroidTool.command"
    return os.path.join(_user_data_dir(), "services_checker_host", filename)


def _services_checker_host_status():
    path = _services_checker_saved_host_path()
    return {
        "saved": os.path.isfile(path),
        "filename": os.path.basename(path),
    }


def _save_services_checker_host(upload):
    filename = os.path.basename(upload.filename or "")
    suffix = os.path.splitext(filename)[1].lower()
    if suffix not in {".command", ".sh", ".cmd", ".bat"}:
        raise ValueError("host_file_must_be_command_or_batch_script")

    target_dir = os.path.dirname(_services_checker_saved_host_path())
    os.makedirs(target_dir, exist_ok=True)
    target = _services_checker_saved_host_path()
    temp_path = ""
    try:
        with tempfile.NamedTemporaryFile(
            prefix="host_",
            suffix=suffix,
            dir=target_dir,
            delete=False,
        ) as temp_file:
            temp_path = temp_file.name
        upload.save(temp_path)
        if os.path.getsize(temp_path) > 2 * 1024 * 1024:
            raise ValueError("host_file_too_large")
        if os.name != "nt":
            os.chmod(temp_path, 0o755)
        os.replace(temp_path, target)
        return target
    finally:
        if temp_path and os.path.exists(temp_path):
            try:
                os.remove(temp_path)
            except OSError:
                pass


def _stop_services_checker_process(process):
    if not process or process.poll() is not None:
        return

    try:
        if os.name == "nt":
            process.terminate()
        else:
            os.killpg(os.getpgid(process.pid), signal.SIGTERM)
    except (OSError, ProcessLookupError):
        return

    deadline = time.time() + 5
    while time.time() < deadline and process.poll() is None:
        time.sleep(0.1)

    if process.poll() is None:
        try:
            if os.name == "nt":
                process.kill()
            else:
                os.killpg(os.getpgid(process.pid), signal.SIGKILL)
        except (OSError, ProcessLookupError):
            pass


def _reload_services_checker():
    with _services_checker_lock:
        owned_process = _services_checker_state.get("process")
        _stop_services_checker_process(owned_process)
        restarted = owned_process is not None
        _services_checker_state.update({
            "module": None,
            "thread": None,
            "port": None,
            "url": None,
            "process": None,
            "source": "",
            "error": "",
        })

    # Let the old Flask/debug-reloader process release port 5000 before
    # launching the selected host script again.
    if restarted:
        deadline = time.time() + 8
        external_url = _services_checker_external_url()
        while time.time() < deadline and _services_checker_ready(external_url):
            time.sleep(0.15)

    return _start_services_checker(), restarted


def _services_checker_external_url():
    return os.getenv(
        "EVENTINSPECTOR_SERVICES_CHECKER_URL",
        SERVICES_CHECKER_EXTERNAL_URL_DEFAULT,
    ).strip().rstrip("/")


def _services_checker_ready(url):
    try:
        response = requests.get(f"{url.rstrip('/')}/", timeout=0.8)
        if not response.ok:
            return False
        body = response.text.lower()
        return any(marker in body for marker in (
            "apk-upload-form",
            "aab-converter-upload-form",
            "services checker",
        ))
    except Exception:
        return False


def _services_checker_uses_shared_keystore(url):
    """Identify the Drive-backed host without trusting a generic root page."""
    try:
        response = requests.get(f"{url.rstrip('/')}/get_keystore_config", timeout=0.8)
        if not response.ok:
            return False
        payload = response.json()
        return bool(
            payload.get("use_hardcoded")
            and payload.get("filename") == SERVICES_CHECKER_KEYSTORE_FILENAME
        )
    except Exception:
        return False


def _find_services_checker_port(preferred=SERVICES_CHECKER_DEFAULT_PORT):
    for port in (preferred,):
        try:
            with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as probe:
                probe.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
                probe.bind(("127.0.0.1", port))
            return port
        except OSError:
            continue
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as probe:
        probe.bind(("127.0.0.1", 0))
        return int(probe.getsockname()[1])


SERVICES_CHECKER_REQUIRED_RESOURCES = (
    "bundletool-all-1.18.1.jar",
    "my-key.keystore",
)


def _services_checker_resource_roots(app_path):
    """Return the explicit resource roots used by every packaged artifact.

    The layout is intentionally platform-neutral. Build targets may place the
    same ``services_checker`` directory under different artifact roots, but
    resource selection is based only on the declared layout and required files,
    never on an inferred operating system.
    """
    app_path = os.path.abspath(app_path)
    meipass = getattr(sys, "_MEIPASS", "") or ""
    executable = getattr(sys, "executable", "") or ""
    executable_dir = os.path.dirname(os.path.abspath(executable)) if executable else ""
    configured_root = os.getenv("EVENTINSPECTOR_BUNDLED_SERVICES_ROOT", "").strip()

    roots = []
    if configured_root:
        roots.append(os.path.abspath(os.path.expanduser(configured_root)))
    roots.extend([
        os.path.dirname(app_path),
        os.path.join(meipass, "services_checker") if meipass else "",
        meipass,
        os.path.join(executable_dir, "services_checker") if executable_dir else "",
        os.path.join(executable_dir, "_internal", "services_checker") if executable_dir else "",
        os.path.join(executable_dir, "..", "Resources", "services_checker") if executable_dir else "",
        os.path.join(executable_dir, "..", "Frameworks", "services_checker") if executable_dir else "",
        os.path.join(SCRIPT_DIR, "services_checker"),
    ])
    unique_roots = []
    seen = set()
    for root in roots:
        root = os.path.abspath(root) if root else ""
        if not root or root in seen:
            continue
        seen.add(root)
        unique_roots.append(root)
    return unique_roots


def _services_checker_bundled_resource_root(app_path):
    """Find a complete Services Checker resource set for this artifact."""
    for resource_root in _services_checker_resource_roots(app_path):
        if all(
            os.path.isfile(os.path.join(resource_root, filename))
            for filename in SERVICES_CHECKER_REQUIRED_RESOURCES
        ):
            return resource_root
    return ""


def _prepare_services_checker_runtime(app_path):
    """Make bundled dependencies importable before dynamically loading app.py."""
    app_path = os.path.abspath(app_path)
    roots = [os.path.dirname(os.path.dirname(app_path))]
    meipass = getattr(sys, "_MEIPASS", "") or ""
    if meipass:
        roots.insert(0, meipass)
    for root in roots:
        if root and os.path.isdir(root) and root not in sys.path:
            sys.path.insert(0, root)

    # An update may replace Python code without carrying large binary assets.
    # Pin the updated module to the complete resource set from this artifact.
    resource_root = _services_checker_bundled_resource_root(app_path)
    if resource_root:
        os.environ["EVENTINSPECTOR_BUNDLED_SERVICES_ROOT"] = resource_root
        os.environ["EVENTINSPECTOR_BUNDLETOOL_PATH"] = os.path.join(
            resource_root, "bundletool-all-1.18.1.jar"
        )
        logging.debug("Services Checker bundled resource root: %s", resource_root)
    else:
        os.environ.pop("EVENTINSPECTOR_BUNDLED_SERVICES_ROOT", None)
        os.environ.pop("EVENTINSPECTOR_BUNDLETOOL_PATH", None)
        logging.error(
            "Services Checker resource contract is incomplete for artifact: %s",
            app_path,
        )
    try:
        importlib.invalidate_caches()
        importlib.import_module("androguard.core.axml")
    except Exception as exc:
        logging.debug("Services Checker androguard preload unavailable: %s", exc)


def _start_services_checker():
    with _services_checker_lock:
        existing_url = _services_checker_state.get("url")
        if existing_url and _services_checker_ready(existing_url):
            return existing_url

        external_url = _services_checker_external_url()
        external_enabled = _services_checker_external_sources_enabled()
        drive_app_path = next(iter(_services_checker_drive_app_candidates()), "") if external_enabled else ""
        external_ready = _services_checker_ready(external_url) if external_enabled else False
        if external_enabled and external_ready and (
            not drive_app_path or _services_checker_uses_shared_keystore(external_url)
        ):
            _services_checker_state.update({
                "url": external_url,
                "port": None,
                "source": "external",
                "error": "",
            })
            return external_url

        # If port 5000 is occupied by the old bundled service, do not attach
        # to it. Import the Drive app on the private local port below instead.
        # This makes Reload self-healing without requiring a client-side shell.
        force_drive_import = bool(external_enabled and external_ready and drive_app_path)

        command_path = next(
            (path for path in _services_checker_command_candidates() if os.path.isfile(path)),
            "",
        )
        if command_path and not force_drive_import:
            log_path = os.path.join(tempfile.gettempdir(), "eventinspector-services-checker.log")
            try:
                with open(log_path, "ab") as log_handle:
                    launch_args = ["/bin/bash", command_path]
                    launch_kwargs = {
                        "cwd": os.path.dirname(command_path) or None,
                        "stdin": subprocess.DEVNULL,
                        "stdout": log_handle,
                        "stderr": subprocess.STDOUT,
                    }
                    if os.name == "nt":
                        launch_args = ["cmd.exe", "/d", "/c", command_path]
                        launch_kwargs["creationflags"] = getattr(
                            subprocess,
                            "CREATE_NEW_PROCESS_GROUP",
                            0,
                        )
                    else:
                        launch_kwargs["start_new_session"] = True
                    process = subprocess.Popen(
                        launch_args,
                        **launch_kwargs,
                    )
            except Exception as exc:
                raise RuntimeError(f"Cannot start Services Checker command: {exc}") from exc

            deadline = time.time() + 15
            while time.time() < deadline:
                if _services_checker_ready(external_url):
                    _services_checker_state.update({
                        "process": process,
                        "url": external_url,
                        "port": None,
                        "source": command_path,
                        "error": "",
                    })
                    return external_url
                if process.poll() is not None:
                    break
                time.sleep(0.2)

            _services_checker_state["error"] = f"command_not_ready:{command_path}"
            raise RuntimeError(
                f"Services Checker did not become ready at {external_url}; "
                f"see {log_path}"
            )

        app_path = next((path for path in _services_checker_file_candidates() if os.path.exists(path)), "")
        if not app_path:
            raise FileNotFoundError(
                "Services Checker command/app.py was not found. "
                "Set EVENTINSPECTOR_SERVICES_COMMAND or install the bundled checker."
            )

        _prepare_services_checker_runtime(app_path)
        module_name = f"eventinspector_services_checker_{os.getpid()}"
        spec = importlib.util.spec_from_file_location(module_name, app_path)
        if not spec or not spec.loader:
            raise RuntimeError(f"Cannot load Services Checker from {app_path}")
        module = importlib.util.module_from_spec(spec)
        sys.modules[module_name] = module
        try:
            spec.loader.exec_module(module)
        except Exception:
            sys.modules.pop(module_name, None)
            raise
        service_app = getattr(module, "app", None)
        if service_app is None:
            raise RuntimeError("Services Checker did not expose a Flask app")

        port = _find_services_checker_port()
        os.environ["SERVICES_CHECKER_HOST"] = "127.0.0.1"
        os.environ["SERVICES_CHECKER_PORT"] = str(port)

        def serve():
            try:
                service_app.run(
                    host="127.0.0.1",
                    port=port,
                    debug=False,
                    use_reloader=False,
                    threaded=True,
                )
            except Exception:
                logging.exception("Services Checker stopped unexpectedly")

        thread = threading.Thread(target=serve, name="services-checker", daemon=True)
        thread.start()
        deadline = time.time() + 12
        service_url = f"http://127.0.0.1:{port}"
        last_error = "service_start_timeout"
        while time.time() < deadline:
            if _services_checker_ready(service_url):
                _services_checker_state.update({
                    "module": module,
                    "thread": thread,
                    "port": port,
                    "url": service_url,
                    "source": app_path,
                    "error": "",
                })
                return service_url
            last_error = "service_root_not_ready"
            time.sleep(0.15)

        _services_checker_state["error"] = last_error
        raise RuntimeError(last_error)

def _resolve_adb():
    adb_env = os.getenv("ADB_PATH")
    if adb_env:
        return adb_env

    # Common SDK locations
    sdk_roots = [
        os.getenv("ANDROID_HOME"),
        os.getenv("ANDROID_SDK_ROOT"),
        os.path.expanduser("~/Library/Android/sdk"),
        os.path.expanduser("~/Android/Sdk"),
    ]
    for root in [r for r in sdk_roots if r]:
        candidate = os.path.join(root, "platform-tools", "adb")
        if os.path.exists(candidate):
            return candidate

    extra_paths = "/opt/homebrew/bin:/usr/local/bin:/usr/bin:/bin:/usr/sbin:/sbin"
    current_path = os.environ.get("PATH", "")
    if extra_paths not in current_path:
        os.environ["PATH"] = f"{extra_paths}:{current_path}" if current_path else extra_paths

    found = shutil.which("adb")
    return found or "adb"

ADB_EXECUTABLE = _resolve_adb()

if os.name == 'nt':
    creation_flags = 0x08000000  # CREATE_NO_WINDOW
else:
    creation_flags = 0

# Bảng tra cứu tên thiết bị
DEVICE_NAMES = {
    "R94Y40MZJ5T": "SS A16",
    "RFCX30DPW6D": "SS A35",
    "FMAEAYHIQ8FEYXPN": "OPPO A18",
    "ZY226DFRH2": "Moto Z4",
    "R5CR1282PAK": "SS S21",
    "F6QCCAGIRSQOVGFQ": "Redmi A3",
    "7ec7bca6": "Xiaomi 13 Lite"
}

IOS_DEVICE_NAMES = {
    "eb6b13cc453f5a53ef07ff7149858a8635d18c10": "Iphone X",
    "00008030-000D54412EC0802E": "Iphone 11 pro",
    "00008120-001C0D3C0C61A01E": "Iphone 15",
    "00008020-001D70442113802E": "Ipad Air",
    "00008030-0009398422F3C02E": "Ipad Gen 9",
    "c1ae4200716a97b5b92a377a255d80fc002e7908": "7 Plus white",
    "2327f3aecd8ddc636571c6a8572f87f4fdbcfac0": "7 Plus black",
}

ANDROID_PACKAGE_GAME_CODES = {
    "com.indiez.nonogram": "NG",
    "com.indiez.train.miner": "TM",
    "com.indiez.idletycoon.horse.racing": "HR",
    "com.indiez.solitaire.word.card.puzzle": "SW",
    "com.nostel.dot.line.puzzle": "KN",
    "com.nostel.parking.car": "CP",
    "com.afk.idle.cat.food.restaurent": "CR",
    "tap.monster.block.away": "TP",
}

# --- DỮ LIỆU TOÀN CỤC ---

# Giới hạn cache để UI không giữ quá nhiều log trong RAM.
MAX_LOAD_ADS_LOGS = 1000
MAX_VALIDATOR_LOGS = 1500
MAX_SPECIFIC_EVENT_LOGS = 1500
MAX_CALLBACK_AD_LOGS = 1500
MAX_ADREVENUE_LOGS = 1500
MAX_PRICE_ROTATION_LOGS = 1500

# 1. Dữ liệu cho Tab Load Ads
load_ads_events = deque(maxlen=MAX_LOAD_ADS_LOGS)
unique_load_ads = set()

# 2. Dữ liệu cho Tab Load Ads Ext
load_ads_ext_events = deque(maxlen=MAX_LOAD_ADS_LOGS)
unique_load_ads_ext = set()

# Trạng thái Recording (Google Sheet) - RIÊNG BIỆT CHO TỪNG TAB
recording_states = {
    "LoadAds": {"is_recording": False, "current_sheet": None, "record_request_id": None},
    "LoadAdsExt": {"is_recording": False, "current_sheet": None, "record_request_id": None}
}

# 3. Dữ liệu cho Tab Validator
validator_results = deque(maxlen=MAX_VALIDATOR_LOGS)
# Validator rows not yet sent to the UI, and the per-row counter.
validator_pending = []
validator_seq = 0
required_params = []  # Manual extra params from UI
default_params = []   # Default params from sheet (apply to all events)
event_specific_params = {}  # event_name -> list of params
validator_active = False

# 3A. Dữ liệu coverage cho Tab Default Ad Events
default_ad_event_config = {
    ad_format: {provider: [] for provider in DEFAULT_AD_EVENT_PROVIDERS}
    for ad_format in DEFAULT_AD_EVENT_FORMATS
}
default_ad_event_hits = set()  # (device_id, provider, ad_format, event_name)
default_ad_event_simple_config = {
    category: {provider: [] for provider in DEFAULT_AD_EVENT_SIMPLE_PROVIDERS[category]}
    for category in DEFAULT_AD_EVENT_SIMPLE_CATEGORIES
}
default_ad_event_simple_hits = set()  # (device_id, category, provider, event_name)
default_ad_event_clients = set()

# 4. Dữ liệu cho Tab Specific Event
event_log_cache = deque(maxlen=MAX_SPECIFIC_EVENT_LOGS)
specific_event_results = []
# Specific Validator rows not yet sent to the UI, and the per-event counter.
specific_event_pending = []
specific_event_seq = 0
# Live tables send new rows at most this often (coalesced deltas).
TABLE_DELTA_INTERVAL_SECONDS = 0.25
specific_event_name_filters = []
specific_event_params_filters = []

# 5. Dữ liệu cho Tab Package Logcat
# The server-side cache is only a replay window for (re)connecting clients.
# Live rows reach the UI as deltas ordered by `seq`, so its size no longer
# limits what the UI can show.
PACKAGE_LOG_SERVER_CACHE_ROWS = 50000
package_log_cache = deque(maxlen=PACKAGE_LOG_SERVER_CACHE_ROWS)
PACKAGE_LOG_UI_MAX_ROWS = 8000
PACKAGE_LOG_UI_MAX_ROWS_IOS = 12000
PACKAGE_LOG_DELTA_INTERVAL_SECONDS = 0.2
PACKAGE_LOG_DELTA_CHUNK_ROWS = 2000
# Fields sent to the UI.  The raw record stays on the server (cache + SQLite)
# and is fetched on demand, so each row is not transmitted twice.
PACKAGE_LOG_UI_FIELDS = (
    "seq", "device_id", "device_name", "time", "time_display",
    "level", "tag", "message", "pid", "tid", "is_error",
)
# `seq` increases for every accepted row and never resets while the app runs.
# `package_log_stream_id` changes whenever capture starts, stops or is
# cleared, so a client can tell a new stream from a gap in the current one.
package_log_seq = 0
package_log_stream_id = 0
package_log_last_emitted_seq = 0
PACKAGE_LOG_DB_QUEUE_MAX_ITEMS = 50000
PACKAGE_LOG_DB_BATCH_ROWS = 500
PACKAGE_LOG_SEQ_INDEX_SQL = (
    "CREATE INDEX IF NOT EXISTS idx_package_log_entries_session_seq ON package_log_entries(session_id, seq)"
)
PACKAGE_LOG_SEQ_INDEX_STARTUP_MAX_ROWS = 20000
# History retention: whole sessions older than `days`, then the oldest
# sessions while the database uses more than `max_bytes`.  Nothing is
# deleted automatically until the user has confirmed a cleanup once.
PACKAGE_LOG_RETENTION_FILENAME = "package_log_retention.json"
PACKAGE_LOG_RETENTION_DEFAULTS = {"days": 14, "max_bytes": 2 * 1024 ** 3, "confirmed": False}
PACKAGE_LOG_RETENTION_DELETE_CHUNK_ROWS = 5000
PACKAGE_LOG_MAINTENANCE_FIRST_DELAY_SECONDS = 30
PACKAGE_LOG_MAINTENANCE_INTERVAL_SECONDS = 3600
MAX_IOS_PACKAGE_LOG_BUFFER_CHARS = 500000
MAX_PACKAGE_LOG_RECORD_CHARS = 200000
target_package_name = ""
active_package_pids = {}
active_logcat_processes = {}
active_ios_package_log_buffers = {}
active_ios_package_log_frame_buffers = {}
active_ios_package_log_stream_modes = {}
active_package_log_session_id = None
package_log_db_queue = Queue(maxsize=PACKAGE_LOG_DB_QUEUE_MAX_ITEMS)
package_log_db_dropped_rows = 0
# Writer health, written to app.log when rows start being dropped, so a report
# shows whether the writer was stuck or rows simply arrived too fast.
package_log_db_enqueued_rows = 0
package_log_db_writer_state = {"last_loop": 0.0, "last_flush": 0.0, "last_flush_rows": 0, "last_flush_ms": 0.0, "flushed_rows": 0}
PACKAGE_LOG_DB_DROP_LOG_INTERVAL_SECONDS = 10.0
_package_log_db_drop_logged_at = 0.0
# Last SQLite write error seen by the writer (empty when healthy).
package_log_db_last_error = ""
# Only tests set this; the production writer runs for the life of the app.
package_log_db_writer_stop = threading.Event()

# 6. Dữ liệu cho Tab Callback & Ads Event
callback_ad_logs = deque(maxlen=MAX_CALLBACK_AD_LOGS)

# 7. Dữ liệu cho Tab AdRevenue
adrevenue_log_cache = []
adrevenue_logs = deque(maxlen=MAX_ADREVENUE_LOGS)
# Rendered Revenue rows (mirrors adrevenue_logs), rows not yet sent, counter.
adrevenue_rendered = []
adrevenue_pending = []
adrevenue_seq = 0
adrevenue_default_params = []
adrevenue_source_params = {}

# 8. Dữ liệu cho Tab Price Rotation
price_rotation_logs = deque(maxlen=MAX_PRICE_ROTATION_LOGS)
# Live tables that send new rows as coalesced deltas (see _live_table_append).
LIVE_TABLE_ROWS = {
    "load_ads": load_ads_events,
    "load_ads_ext": load_ads_ext_events,
    "callback": callback_ad_logs,
    "price_rotation": price_rotation_logs,
}
LIVE_TABLE_DELTA_EVENTS = {
    "load_ads": "load_ads_delta",
    "load_ads_ext": "load_ads_ext_delta",
    "callback": "callback_ad_delta",
    "price_rotation": "price_rotation_delta",
}
LIVE_TABLE_PENDING = {name: [] for name in LIVE_TABLE_ROWS}
live_table_seq = 0
PRICE_ROTATION_PREFIX = "[Ad,RewardedBidding"
PRICE_ROTATION_PREFIXES = (
    ("Rewarded", "[Ad,RewardedBidding"),
    ("Interstitial", "[Ad,InterstitialBidding"),
    ("Rewarded", "[Ad,Rewarded"),
    ("Interstitial", "[Ad,Interstitial"),
    ("Banner", "[Ad,Banner"),
    ("MREC", "[Ad,MREC"),
)
_ASCII_LOWER = str.maketrans("ABCDEFGHIJKLMNOPQRSTUVWXYZ", "abcdefghijklmnopqrstuvwxyz")
PRICE_ROTATION_HIDDEN_TYPES = frozenset({"ascendx", "cloudx"})
PRICE_ROTATION_TYPE_ALIASES = {
    "max": "max",
    "applovin": "max",
    "applovinmax": "max",
    "ascendx": "ascendx",
    "cloudx": "cloudx",
}


def _normalize_price_rotation_type(value):
    token = re.sub(r"[^a-z0-9]+", "", str(value or "").strip().casefold())
    return PRICE_ROTATION_TYPE_ALIASES.get(token, token)

# 9. Dữ liệu cho Tab SDK Check
sdk_check_search_list = []
sdk_check_results = {}
sdk_check_input_list = []
sdk_check_active = False
sdk_check_expected_map = {}
sdk_check_runtime_state = {}
sdk_check_current_network = {}
sdk_check_expected_order = []
sdk_max_ios_pending_lines = {}
sdk_max_ios_core_pending_lines = {}
active_platform = "android"
platform_generation = 0

# Dữ liệu hệ thống chung
active_log_readers = {}
active_ios_log_readers = {}
active_ios_log_processes = {}
active_ios_log_started_at = {}
active_ios_log_last_seen = {}
active_ios_log_commands = {}
ios_device_missing_polls = {}
connected_devices_info = []
installation_id_state = {}
# SDK Check, Android: "Initializing Firebase Crashlytics <version> for <package>"
# seen per device and app.  Other apps log it too (Samsung Game Launcher with
# 18.2.13 whenever a game opens, VPNs, keyboards...), so only the game's own
# line may fill the Firebase Crashlytics row.
sdk_crashlytics_versions_by_package = {}
# iOS SDK Check: the syslog holds every app on the device. Firebase versions are
# kept per process and shown only for the game's process (the Package Log target,
# or the process that printed the ad-network SDK lines this check reads).
sdk_ios_firebase_by_process = {}
sdk_ios_game_process = {}
# Android: logcat PID -> package (from "Initializing Firebase Crashlytics ... for <pkg>")
# and the PIDs that printed ad-network lines (= the game).
sdk_android_pid_package = {}
sdk_android_game_pids = {}
ANDROID_LOGCAT_PID_PATTERN = re.compile(r'^\s*\d{2}-\d{2}\s+\d{2}:\d{2}:\d{2}\.\d+\s+(\d+)\s+\d+\s+[VDIWEFA]\s')
IOS_SYSLOG_PROCESS_PATTERN = re.compile(
    r'^\s*(?:[A-Z][a-z]{2}\s+\d{1,2}\s+\d{2}:\d{2}:\d{2}(?:\.\d+)?\s+\S+'
    r'|\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}:\d{2}(?:\.\d+)?)\s+([^\s\[({]+)[({\[]'
)
SDK_CRASHLYTICS_IGNORED_PACKAGES = {
    "com.samsung.android.game.gamehome",
    "com.samsung.android.game.gametools",
    "com.samsung.android.game.gos",
}
is_paused = False
# Several tab refresh/emit paths legitimately call a helper that takes the
# same runtime lock (for example profile refresh -> default-ad-event payload).
# A plain Lock turns that harmless re-entry into a permanent server-wide
# deadlock, leaving Package Log alive while the page/profile APIs hang.
lock = threading.RLock()
record_dedup_lock = threading.Lock()

# A single physical log record can reach the iOS readers more than once when
# the relay reconnects or when a generic event is dispatched through both the
# callback and event paths.  Keep a bounded exact-record index per tab so the
# UI/cache/export pipeline stores one copy of the same device record.
RECORD_DEDUP_LIMITS = {
    "load_ads": MAX_LOAD_ADS_LOGS * 2,
    "load_ads_ext": MAX_LOAD_ADS_LOGS * 2,
    "validator": MAX_VALIDATOR_LOGS * 2,
    "specific": MAX_SPECIFIC_EVENT_LOGS * 2,
    "callback": MAX_CALLBACK_AD_LOGS * 2,
    "adrevenue": MAX_ADREVENUE_LOGS * 2,
    "price_rotation": MAX_PRICE_ROTATION_LOGS * 2,
    "package": 30000,
}
record_dedup_seen = {name: set() for name in RECORD_DEDUP_LIMITS}
record_dedup_order = {
    name: deque(maxlen=limit)
    for name, limit in RECORD_DEDUP_LIMITS.items()
}


def _accept_exact_record(bucket, device_id, raw_log, *identity_parts):
    """Return 0 when this exact device record was already accepted.

    Otherwise return its occurrence number: 1, or 2, 3... when an iPhone
    printed the same record again (see ``_begin_ios_log_line``).

    Callers may hold ``lock``; this helper uses its own small lock so it is
    safe for the background iOS reader and the socket/UI threads together.
    The raw log includes the source timestamp in normal syslog formats, so
    genuinely separate events remain distinct while replayed identical lines
    collapse to one record.
    """
    if bucket not in record_dedup_seen:
        return 1
    key = (
        str(device_id or "").strip(),
        *(str(part or "").strip() for part in identity_parts),
        str(raw_log or "").strip(),
    )
    with record_dedup_lock:
        occurrence = 1
        line_number = ios_line_numbers.get(key[0])
        if line_number is not None and bucket != "package":
            counts = ios_record_counts.setdefault(key[0], {})
            occurrence, counted_at = counts.pop((bucket, key), (0, None))
            if counted_at != line_number:
                occurrence += 1
            counts[(bucket, key)] = (occurrence, line_number)
            if len(counts) > IOS_RECORD_COUNT_LIMIT:
                counts.pop(next(iter(counts)))
            if occurrence > 1:
                key += (occurrence,)
        seen = record_dedup_seen[bucket]
        if key in seen:
            return 0
        order = record_dedup_order[bucket]
        if order.maxlen and len(order) >= order.maxlen:
            seen.discard(order[0])
        order.append(key)
        seen.add(key)
        return occurrence


# How often each exact line was read from the current log stream, per device.
package_stream_line_counts = {}
# The same for the event tabs on iOS: the physical line being processed, and
# {(bucket, record): (occurrence, line it was last counted at)} per device.
IOS_RECORD_COUNT_LIMIT = 30000
ios_line_numbers = {}
ios_record_counts = {}


def _begin_package_log_stream(device_id):
    """A new log process starts: lines it replays count from one again."""
    device = str(device_id or "").strip()
    with record_dedup_lock:
        package_stream_line_counts.pop(device, None)
        ios_record_counts.pop(device, None)


def _begin_ios_log_line(device_id):
    """The iOS reader moves to the next physical line.

    One line can reach a tab through two paths and must give one row. The same
    record on a later line is a second event: iOS syslog time has no
    milliseconds, so two equal events in one second look identical.
    """
    device = str(device_id or "").strip()
    with record_dedup_lock:
        ios_line_numbers[device] = ios_line_numbers.get(device, 0) + 1


def _package_line_occurrence(device_id, raw_text):
    """Number of times the current stream has printed this exact line.

    iOS syslog time has no milliseconds, so a game prints many identical lines
    in one second (LevelPlay: "Adapter - Version 5.10.0" for several networks).
    Those are separate records and must all be kept, in order. A reconnect
    replays old lines from the first one, so they get the numbers they had
    before and are still recognised as replays.
    """
    with record_dedup_lock:
        counts = package_stream_line_counts.setdefault(str(device_id or "").strip(), {})
        number = counts.pop(raw_text, 0) + 1
        counts[raw_text] = number
        if len(counts) > RECORD_DEDUP_LIMITS["package"]:
            counts.pop(next(iter(counts)))
        return number


def _clear_record_dedup(bucket=None):
    names = (bucket,) if bucket else tuple(record_dedup_seen)
    with record_dedup_lock:
        if "package" in names:
            package_stream_line_counts.clear()
        if bucket is None:
            ios_line_numbers.clear()
            ios_record_counts.clear()
        for name in names:
            if name not in record_dedup_seen:
                continue
            record_dedup_seen[name].clear()
            record_dedup_order[name].clear()


def _append_callback_ad_row(row):
    """Append and emit a callback row only once for an exact source record."""
    with lock:
        repeat = _accept_exact_record(
            "callback",
            row.get("device_id", ""),
            row.get("raw_log", ""),
            row.get("type", ""),
            row.get("event_name", ""),
        )
        if not repeat:
            return False
        if repeat > 1:
            row["repeat"] = repeat
        _live_table_append("callback", row)
        snapshot = True
    return True


incomplete_impression_logs = {} # Buffer cho logs bị ngắt dòng
# InPlayAds (Adverty5/Gadsme) lines whose JSON was cut by the log transport;
# each continuation repeats "[InPlayAds,...] Service->Method: ".  device_id -> state.
incomplete_inplayads_logs = {}
INPLAYADS_JOIN_MAX_LINES = 40
INPLAYADS_JOIN_MAX_WAIT_SECONDS = 3.0
incomplete_ios_adrevenue_logs = {} # Buffer cho iOS AdRevenue logs bị ngắt dòng
incomplete_ios_load_ads_ext_logs = {} # Buffer riêng cho Load Ads đọc AppMetrica AdRevenue iOS
incomplete_ios_max_load_ads_logs = {} # Buffer cho MAX Load Ads viewability logs nhiều dòng
incomplete_adjust_adrevenue_logs = {} # Buffer cho Adjust callback/partner params bị ngắt dòng
incomplete_ios_event_logs = {} # Buffer cho TrackingService event JSON bị xuống dòng trên iOS
incomplete_android_event_logs = {} # Buffer cho TrackingService event JSON bị adb logcat wrap dòng
adb_error_counter = 0
IOS_LOG_STALL_TIMEOUT_SECONDS = 60
IOS_DEVICE_MISSING_GRACE_POLLS = 2
# A reader that delivered data this recently is never stopped just because
# device discovery missed the phone (usbmux on Windows often returns an
# empty list for a moment while the syslog stream keeps working).
IOS_LOG_HEALTHY_SECONDS = 20
# iOS syslog is chatty (~170 lines/s measured), so an alive reader with no
# data for this long while the phone is still connected is stuck: restart it.
IOS_LOG_STALL_RESTART_SECONDS = 30
# While every reader is healthy, run `tidevice list` only this often instead
# of every pass, to keep fewer usbmux connections open at the same time.
IOS_DISCOVERY_SLOW_INTERVAL_SECONDS = 15
ios_discovery_cache = {"at": 0.0, "ids": set()}


def _get_package_db_connection():
    conn = sqlite3.connect(PACKAGE_LOG_DB_PATH, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    return conn


def _init_package_log_db():
    conn = _get_package_db_connection()
    try:
        conn.execute("PRAGMA journal_mode=WAL")
        conn.execute("PRAGMA synchronous=NORMAL")
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS package_log_sessions (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                package_id TEXT NOT NULL,
                started_at REAL NOT NULL,
                ended_at REAL,
                status TEXT NOT NULL DEFAULT 'running'
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS package_log_entries (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                session_id INTEGER NOT NULL,
                created_at REAL NOT NULL,
                time_display TEXT,
                device_id TEXT,
                device_name TEXT,
                level TEXT,
                tag TEXT,
                message TEXT,
                raw_log TEXT,
                is_error INTEGER NOT NULL DEFAULT 0,
                FOREIGN KEY(session_id) REFERENCES package_log_sessions(id)
            )
            """
        )
        conn.execute("CREATE INDEX IF NOT EXISTS idx_package_log_entries_session ON package_log_entries(session_id, id)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_package_log_sessions_started ON package_log_sessions(started_at DESC)")
        # Live rows carry a `seq`; older databases gain the column in place.
        # ADD COLUMN only rewrites the schema, so it stays instant on a large
        # history file.  No index is built here: that would scan the whole
        # table at startup and block the writer.
        entry_columns = {row[1] for row in conn.execute("PRAGMA table_info(package_log_entries)")}
        if "seq" not in entry_columns:
            conn.execute("ALTER TABLE package_log_entries ADD COLUMN seq INTEGER")
        # Sessions keep their own row count so the history list never has to
        # count millions of rows.  Older databases get NULL here and are
        # backfilled once in the background (_backfill_package_log_row_counts).
        session_columns = {row[1] for row in conn.execute("PRAGMA table_info(package_log_sessions)")}
        if "row_count" not in session_columns:
            conn.execute("ALTER TABLE package_log_sessions ADD COLUMN row_count INTEGER")
        # Platform of the capture (android / ios).  Older sessions keep NULL
        # and are resolved from the package id when listed.
        if "platform" not in session_columns:
            conn.execute("ALTER TABLE package_log_sessions ADD COLUMN platform TEXT")
        # A session still marked 'running' at startup was left behind by a
        # crash or force-quit.  Close it at its last saved row.
        conn.execute(
            """
            UPDATE package_log_sessions
            SET status = 'interrupted',
                ended_at = COALESCE(
                    (SELECT e.created_at FROM package_log_entries e
                     WHERE e.session_id = package_log_sessions.id
                     ORDER BY e.id DESC LIMIT 1),
                    started_at
                )
            WHERE status = 'running'
            """
        )
        # The (session_id, seq) index speeds up scroll-back.  Build it now
        # only while the table is small; a large history gets it from
        # Compact so startup never scans the whole file.
        small_table = conn.execute(
            "SELECT COUNT(*) FROM (SELECT 1 FROM package_log_entries LIMIT ?)",
            (PACKAGE_LOG_SEQ_INDEX_STARTUP_MAX_ROWS + 1,),
        ).fetchone()[0] <= PACKAGE_LOG_SEQ_INDEX_STARTUP_MAX_ROWS
        if small_table:
            conn.execute(PACKAGE_LOG_SEQ_INDEX_SQL)
        conn.commit()
    finally:
        conn.close()


def _backfill_package_log_row_counts():
    """Fill row_count for sessions recorded before the column existed.

    One UPDATE computes every missing count under the write lock, so it
    cannot race with the writer's increments: rows written earlier are
    counted here, rows written later are added by the writer.
    """
    conn = _get_package_db_connection()
    try:
        cur = conn.execute(
            """
            UPDATE package_log_sessions
            SET row_count = (SELECT COUNT(*) FROM package_log_entries e WHERE e.session_id = package_log_sessions.id)
            WHERE row_count IS NULL
            """
        )
        conn.commit()
        return cur.rowcount
    finally:
        conn.close()


def _package_log_retention_path():
    return os.path.join(os.path.dirname(PACKAGE_LOG_DB_PATH), PACKAGE_LOG_RETENTION_FILENAME)


def _load_package_log_retention():
    cfg = dict(PACKAGE_LOG_RETENTION_DEFAULTS)
    try:
        with open(_package_log_retention_path(), "r", encoding="utf-8") as handle:
            stored = json.load(handle)
        if isinstance(stored, dict):
            cfg.update({key: stored[key] for key in PACKAGE_LOG_RETENTION_DEFAULTS if key in stored})
    except FileNotFoundError:
        pass
    except Exception as exc:
        logging.warning("Package Log retention config unreadable, using defaults: %s", exc)
    try:
        cfg["days"] = max(1, int(cfg["days"]))
    except (TypeError, ValueError):
        cfg["days"] = PACKAGE_LOG_RETENTION_DEFAULTS["days"]
    try:
        cfg["max_bytes"] = max(64 * 1024 ** 2, int(cfg["max_bytes"]))
    except (TypeError, ValueError):
        cfg["max_bytes"] = PACKAGE_LOG_RETENTION_DEFAULTS["max_bytes"]
    cfg["confirmed"] = bool(cfg.get("confirmed"))
    return cfg


def _save_package_log_retention(cfg):
    path = _package_log_retention_path()
    tmp_path = f"{path}.tmp"
    with open(tmp_path, "w", encoding="utf-8") as handle:
        json.dump({key: cfg[key] for key in PACKAGE_LOG_RETENTION_DEFAULTS}, handle, indent=2)
    os.replace(tmp_path, path)


def _package_log_db_usage(conn):
    page_size = conn.execute("PRAGMA page_size").fetchone()[0]
    page_count = conn.execute("PRAGMA page_count").fetchone()[0]
    free_pages = conn.execute("PRAGMA freelist_count").fetchone()[0]
    file_bytes = 0
    for suffix in ("", "-wal"):
        try:
            file_bytes += os.path.getsize(PACKAGE_LOG_DB_PATH + suffix)
        except OSError:
            pass
    return {
        "file_bytes": file_bytes,
        "used_bytes": (page_count - free_pages) * page_size,
        "free_bytes": free_pages * page_size,
    }


def _package_log_session_rows(conn):
    return conn.execute(
        """
        SELECT s.id, s.package_id, s.started_at, s.ended_at, s.status,
               CASE WHEN s.row_count IS NULL
                    THEN (SELECT COUNT(*) FROM package_log_entries e WHERE e.session_id = s.id)
                    ELSE s.row_count END AS row_count
        FROM package_log_sessions s
        ORDER BY s.started_at ASC, s.id ASC
        """
    ).fetchall()


def _package_log_retention_plan(conn, cfg, now=None):
    """Sessions the policy would delete, oldest first, with the reason.

    The live session and anything still marked 'running' are never chosen.
    Size is estimated from the average stored row, which is cheap and close
    enough to decide how many old sessions to drop.
    """
    now = time.time() if now is None else now
    with lock:
        protected = {active_package_log_session_id} if active_package_log_session_id else set()
    sessions = _package_log_session_rows(conn)
    usage = _package_log_db_usage(conn)
    total_rows = sum(row["row_count"] or 0 for row in sessions)
    bytes_per_row = (usage["used_bytes"] / total_rows) if total_rows else 0
    cutoff = now - cfg["days"] * 86400
    deletable = [row for row in sessions if row["id"] not in protected and row["status"] != "running"]
    plan = []
    chosen = set()
    for row in deletable:
        if (row["started_at"] or 0) < cutoff:
            plan.append({"id": row["id"], "reason": "age", "rows": row["row_count"] or 0})
            chosen.add(row["id"])
    estimated_used = usage["used_bytes"] - sum(item["rows"] for item in plan) * bytes_per_row
    for row in deletable:
        if estimated_used <= cfg["max_bytes"]:
            break
        if row["id"] in chosen:
            continue
        plan.append({"id": row["id"], "reason": "size", "rows": row["row_count"] or 0})
        chosen.add(row["id"])
        estimated_used -= (row["row_count"] or 0) * bytes_per_row
    by_id = {row["id"]: row for row in sessions}
    for item in plan:
        row = by_id[item["id"]]
        item["package_id"] = row["package_id"]
        item["started_at"] = row["started_at"]
    return {
        "sessions": plan,
        "rows": sum(item["rows"] for item in plan),
        "estimated_bytes": int(sum(item["rows"] for item in plan) * bytes_per_row),
        "usage": usage,
        "total_sessions": len(sessions),
        "total_rows": total_rows,
    }


def _delete_package_log_session(conn, session_id):
    """Delete one session in small transactions so the writer is never blocked long."""
    deleted = 0
    while True:
        cur = conn.execute(
            "DELETE FROM package_log_entries WHERE id IN "
            "(SELECT id FROM package_log_entries WHERE session_id = ? LIMIT ?)",
            (session_id, PACKAGE_LOG_RETENTION_DELETE_CHUNK_ROWS),
        )
        conn.commit()
        deleted += cur.rowcount
        if cur.rowcount < PACKAGE_LOG_RETENTION_DELETE_CHUNK_ROWS:
            break
    conn.execute("DELETE FROM package_log_sessions WHERE id = ?", (session_id,))
    conn.commit()
    return deleted


def _apply_package_log_retention(confirmed_by_user=False, now=None):
    """Run the retention policy.  The first run needs the user's confirmation."""
    cfg = _load_package_log_retention()
    if not cfg["confirmed"] and not confirmed_by_user:
        return {"ok": False, "error": "confirmation_required"}
    if confirmed_by_user and not cfg["confirmed"]:
        cfg["confirmed"] = True
        _save_package_log_retention(cfg)
    conn = _get_package_db_connection()
    try:
        plan = _package_log_retention_plan(conn, cfg, now=now)
        deleted_sessions = 0
        deleted_rows = 0
        for item in plan["sessions"]:
            with lock:
                if item["id"] == active_package_log_session_id:
                    continue
            deleted_rows += _delete_package_log_session(conn, item["id"])
            deleted_sessions += 1
        usage = _package_log_db_usage(conn)
    finally:
        conn.close()
    if deleted_sessions:
        logging.info("Package Log retention removed %s sessions / %s rows", deleted_sessions, deleted_rows)
    return {
        "ok": True,
        "deleted_sessions": deleted_sessions,
        "deleted_rows": deleted_rows,
        "usage": usage,
        "policy": {key: cfg[key] for key in ("days", "max_bytes", "confirmed")},
    }


def _package_log_maintenance_loop():
    """Background upkeep: backfill row counts, then apply retention hourly
    (only after the user has confirmed a cleanup once)."""
    try:
        _backfill_package_log_row_counts()
    except Exception as exc:
        logging.warning("Package Log row-count backfill failed: %s", exc)
    time.sleep(PACKAGE_LOG_MAINTENANCE_FIRST_DELAY_SECONDS)
    while True:
        try:
            if _load_package_log_retention()["confirmed"]:
                _apply_package_log_retention()
        except Exception as exc:
            logging.warning("Package Log retention pass failed: %s", exc)
        time.sleep(PACKAGE_LOG_MAINTENANCE_INTERVAL_SECONDS)


def _start_package_log_session(package_id):
    conn = _get_package_db_connection()
    try:
        cur = conn.execute(
            "INSERT INTO package_log_sessions (package_id, started_at, status, row_count, platform) VALUES (?, ?, 'running', 0, ?)",
            (package_id, time.time(), "ios" if active_platform == "ios" else "android"),
        )
        conn.commit()
        return cur.lastrowid
    finally:
        conn.close()


def _finish_package_log_session(session_id):
    if not session_id:
        return
    conn = _get_package_db_connection()
    try:
        conn.execute(
            "UPDATE package_log_sessions SET ended_at = ?, status = 'stopped' WHERE id = ?",
            (time.time(), session_id),
        )
        conn.commit()
    finally:
        conn.close()


def _enqueue_package_log_db_row(item):
    """Put one Package Log row on a bounded queue.

    The live table is already bounded, but the SQLite writer used to have an
    unbounded queue.  A reconnect or a slow/locked database could therefore
    retain every raw log string in RAM even after the UI had been cleared.
    Keep the newest rows and drop the oldest pending write when the writer
    falls behind; rows already committed to SQLite remain available in the
    history view.
    """
    global package_log_db_dropped_rows, package_log_db_enqueued_rows
    try:
        package_log_db_queue.put_nowait(item)
        package_log_db_enqueued_rows += 1
        return True
    except Full:
        try:
            package_log_db_queue.get_nowait()
            package_log_db_dropped_rows += 1
        except Empty:
            pass
        _log_package_log_db_drop()
        try:
            package_log_db_queue.put_nowait(item)
            package_log_db_enqueued_rows += 1
            return True
        except Full:
            package_log_db_dropped_rows += 1
            return False


def _log_package_log_db_drop(now=None):
    """Write one app.log line about the writer when rows start dropping (throttled)."""
    global _package_log_db_drop_logged_at
    now = time.time() if now is None else now
    if now - _package_log_db_drop_logged_at < PACKAGE_LOG_DB_DROP_LOG_INTERVAL_SECONDS:
        return False
    _package_log_db_drop_logged_at = now
    state = package_log_db_writer_state

    def age(stamp):
        return f"{now - stamp:.1f}s" if stamp else "never"

    logging.warning(
        "Package Log DB queue full, dropping rows: dropped=%d queued=%d enqueued=%d flushed=%d "
        "writer_loop_age=%s last_flush_age=%s last_flush=%d rows in %.1f ms last_error=%s platform=%s",
        package_log_db_dropped_rows, package_log_db_queue.qsize(), package_log_db_enqueued_rows,
        state["flushed_rows"], age(state["last_loop"]), age(state["last_flush"]),
        state["last_flush_rows"], state["last_flush_ms"], package_log_db_last_error or "-", active_platform,
    )
    return True


def _drain_package_log_db_queue():
    """Discard writes that belong to a capture the user just stopped/cleared."""
    drained = 0
    while True:
        try:
            package_log_db_queue.get_nowait()
            drained += 1
        except Empty:
            return drained


def _package_log_db_writer():
    """Persist queued Package Log rows; never let one SQLite error stop it.

    A failed write (locked database during Clear History, disk full, ...)
    used to end this thread silently, after which every new row was dropped.
    Now the batch is kept and retried with a fresh connection, and the error
    is exposed through ``package_log_db_last_error`` for the UI.
    """
    global package_log_db_last_error, package_log_db_dropped_rows
    conn = None
    batch = []
    last_flush = time.time()
    retry_delay = 0.5

    def flush():
        nonlocal conn, batch, last_flush
        if not batch:
            return
        started = time.perf_counter()
        if conn is None:
            conn = _get_package_db_connection()
        conn.executemany(
            """
            INSERT INTO package_log_entries
            (session_id, created_at, time_display, device_id, device_name, level, tag, message, raw_log, is_error, seq)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            batch,
        )
        per_session = {}
        for item in batch:
            per_session[item[0]] = per_session.get(item[0], 0) + 1
        conn.executemany(
            "UPDATE package_log_sessions SET row_count = row_count + ? WHERE id = ?",
            [(count, session_id) for session_id, count in per_session.items()],
        )
        conn.commit()
        last_flush = time.time()
        package_log_db_writer_state.update(
            last_flush=last_flush,
            last_flush_rows=len(batch),
            last_flush_ms=(time.perf_counter() - started) * 1000,
            flushed_rows=package_log_db_writer_state["flushed_rows"] + len(batch),
        )
        batch = []

    while not package_log_db_writer_stop.is_set() or batch:
        if package_log_db_writer_stop.is_set() and conn is None and package_log_db_last_error:
            break
        package_log_db_writer_state["last_loop"] = time.time()
        try:
            item = package_log_db_queue.get(timeout=0.5)
            batch.append(item)
            # Take whatever else is already waiting, up to one batch.
            while len(batch) < PACKAGE_LOG_DB_BATCH_ROWS:
                try:
                    batch.append(package_log_db_queue.get_nowait())
                except Empty:
                    break
        except Empty:
            pass
        if not batch or (
            len(batch) < PACKAGE_LOG_DB_BATCH_ROWS
            and time.time() - last_flush < 0.5
            and not package_log_db_writer_stop.is_set()
        ):
            continue
        try:
            flush()
            if package_log_db_last_error:
                package_log_db_last_error = ""
            retry_delay = 0.5
        except Exception as exc:
            package_log_db_last_error = f"{type(exc).__name__}: {exc}"
            logging.warning("Package Log DB write failed, will retry: %s", package_log_db_last_error)
            try:
                if conn is not None:
                    conn.rollback()
                    conn.close()
            except Exception:
                pass
            conn = None
            # Bound memory while the database stays unavailable: keep the
            # newest rows and count every row given up.
            overflow = len(batch) - PACKAGE_LOG_DB_QUEUE_MAX_ITEMS
            if overflow > 0:
                del batch[:overflow]
                package_log_db_dropped_rows += overflow
            time.sleep(retry_delay)
            retry_delay = min(retry_delay * 2, 5.0)
    if conn is not None:
        try:
            conn.close()
        except Exception:
            pass


# --- REGEX PATTERNS ---

# Pattern cho Load Ads (Unity)
UNITY_TRACKING_PATTERN = re.compile(r'\[\s*Tracking\s*\]\s*TrackingService->Track:\s*(\{"eventName":"ad_impression".*)')

# Pattern cho Load Ads MAX (AppLovin MAX revenue callback).  MAX writes the
# ad format and network name inside MediatedAd; keep the marker exact so
# unrelated AppLovin diagnostics never become Load Ads rows.
MAX_LOAD_ADS_REVENUE_KEYWORD = "MaxAdRevenueListener.onAdRevenuePaid"
MAX_LOAD_ADS_FORMAT_PATTERN = re.compile(r"\bformat\s*=\s*([A-Za-z0-9_-]+)", re.IGNORECASE)
MAX_LOAD_ADS_NETWORK_PATTERN = re.compile(r"\bnetworkName\s*=\s*(['\"])(.*?)\1", re.IGNORECASE)
MAX_LOAD_ADS_IOS_DELEGATE_KEYWORDS = (
    "didDisplayAd:",
    "didPayRevenueForAd:",
)
MAX_LOAD_ADS_IOS_DELEGATE_NETWORK_PATTERN = re.compile(
    r"\bnetworkName\s*=\s*(?:'([^']+)'|\"([^\"]+)\"|([^,\]\r\n]+))",
    re.IGNORECASE,
)
MAX_LOAD_ADS_VIEWABILITY_KEYWORD = "Reporting mediated_ad_viewability_impression_called"
MAX_LOAD_ADS_IOS_FORMAT_PATTERN = re.compile(
    r"[\"']?ad_format[\"']?\s*(?:=|:)\s*(?:\"([^\"]+)\"|'([^']+)'|([A-Za-z0-9_-]+))",
    re.IGNORECASE,
)
MAX_LOAD_ADS_IOS_NETWORK_PATTERN = re.compile(
    r"[\"']?network_name[\"']?\s*(?:=|:)\s*(?:\"([^\"]+)\"|'([^']+)'|([^;\s}]+))",
    re.IGNORECASE,
)
MAX_LOAD_ADS_IOS_ADAPTER_CLASS_PATTERN = re.compile(
    r"[\"']?adapter_class[\"']?\s*(?:=|:)\s*(?:\"([^\"]+)\"|'([^']+)'|([^;\s}]+))",
    re.IGNORECASE,
)
MAX_LOAD_ADS_IOS_ADAPTER_VERSION_PATTERN = re.compile(
    r"[\"']?adapter_version[\"']?\s*(?:=|:)\s*(?:\"([^\"]+)\"|'([^']+)'|([^;\s}]+))",
    re.IGNORECASE,
)

# Pattern cho Load Ads: LevelPlay (Ironsource) "ad displayed" callbacks, e.g.
#   LevelPlayRewardedAdListener.onAdDisplayed() adInfo: ... adFormat: rewarded_video, ... adNetwork: bidmachine, ...
#   LevelPlayBannerAdViewListener.onBannerAdDisplayed() adInfo: ... adFormat: banner, ...
# The legacy onAdOpened() line is the same impression, so only the displayed
# callback becomes a row.
LEVELPLAY_LOAD_ADS_DISPLAYED_PATTERN = re.compile(
    r'LevelPlay\w*Listener\.on(?:Banner)?AdDisplayed\(\)\s*adInfo:(.*)$'
)
LEVELPLAY_LOAD_ADS_FIELD_PATTERN = re.compile(r'(?:^|,)\s*([A-Za-z]+):\s*([^,]*)')
LEVELPLAY_LOAD_ADS_FORMATS = {
    "rewarded_video": "REWARDED",
    "rewarded": "REWARDED",
    "interstitial": "INTERSTITIAL",
    "banner": "BANNER",
    "native_ad": "NATIVE",
}

# Pattern cho Load Ads Ext (AppMetrica)
METRICA_TRACKING_PATTERN = re.compile(r'Event sent: ad_impression with value\s*(\{.*\})')
LOAD_ADS_EXT_ADREVENUE_PATTERN = re.compile(r'AdRevenue Received:\s*AdRevenue\{(.*)\}', re.IGNORECASE)
IOS_LOAD_ADS_EXT_ADREVENUE_KEYWORDS = (
    "AppMetricaTrackingHandler->_Handle:",
    "AppMetricaAdRevenueTrackingHandler->Handle:",
    "Appmetrica TrackAdRevenueEventForOther:",
    "AppMetrica TrackAdRevenueEventForOther:",
    "Appmetrica TrackAdRevenueEvent:",
    "AppMetrica TrackAdRevenueEvent:",
)
METRICA_REGULAR_EVENT_PATTERN = re.compile(
    r'Event received on service:\s*EVENT_TYPE_REGULAR\s+with name\s+([A-Za-z0-9_.$-]+)\s+with value\s*(\{.*\})'
)
TRACKING_SERVICE_EVENT_PATTERN = re.compile(
    r'TrackingService\s*->\s*(?:Track|_LogEvent)\s*:',
    re.IGNORECASE,
)
ANDROID_LOG_RECORD_START_PATTERN = re.compile(
    r'^\d{2}-\d{2}\s+\d{2}:\d{2}:\d{2}(?:\.\d+)?\s+',
)

# Patterns cũ của Log Checker
OLD_EVENT_LOG_PATTERN = re.compile(r'\[\s*Tracking\s*\]\s*TrackingService->Track:\s*(\{"eventName":.*)')
IOS_FIREBASE_EVENT_PATTERN = re.compile(
    r'\[\s*Tracking\s*\]\s*TrackingService->_LogEvent:\s*(\{.*\})',
    re.IGNORECASE
)
LEVELPLAY_IMPRESSION_DATA_MAPPER_KEYWORD = "LevelPlayAdImpressionEventMapper->Map"
# AppLovin MAX callbacks written by the game's MAX routes, e.g.
# "[Ad,Interstitial, MAX] MaxInterstitialRoute->_OnAdRevenuePaid: {...}".
# The route names the ad type; only On... callbacks are listed (TryLoad,
# _SetState and _LogCallback are route bookkeeping, not ad callbacks).
MAX_CALLBACK_PATTERN = re.compile(r"\bMax(Rewarded|Interstitial|Banner|Mrec)Route->_?(On\w+)", re.IGNORECASE)
CALLBACK_LOG_PATTERN = re.compile(
    r"(LevelPlayAdImpressionEventMapper->Map|_OnImpressionDataReadyEvent|"
    r"_OnLevelPlayImpressionDataReadyEvent|LevelPlayInterstitialAdListener|"
    r"LevelPlayBannerAdViewListener|LevelPlayRewardedAdListener|"
    r"Receive Ironsource Impression Data LevelPlayImpressionData)"
)
ADREVENUE_LOG_PATTERN = re.compile(r"AdRevenue Received:\s*AdRevenue\{(.*)\}")
APPSFLYER_ADREVENUE_PATTERN = re.compile(r"\b(ADREVENUE)-\d+:\s*preparing data:\s*(\{.*\})", re.IGNORECASE)
SDK_CHECK_SEARCH_PATTERN = re.compile(r'"search_pattern"\s*:\s*["\'](.*?)["\']')
GADSME_SERVICE_KEYWORD = "[InPlayAds,Gadsme]"
ADVERTY5_KEYWORD = "[InPlayAds,Adverty]"
SDK_HEADER_PATTERN = re.compile(r'-{5,}\s*(.*?)\s*-{5,}')
SDK_VERSION_LINE_PATTERN = re.compile(r'SDK\s+Version\s*[-–—]\s*(.+)$', re.IGNORECASE)
SDK_ADAPTER_VERSION_LINE_PATTERN = re.compile(r'Adapter\s+Version\s*[-–—]\s*(.+)$', re.IGNORECASE)
IOS_SDK_VERSION_LINE_PATTERN = re.compile(r'SDK\s*[-–—]\s*Version\s+([0-9]+(?:\.[0-9]+)+)', re.IGNORECASE)
IOS_ADAPTER_VERSION_LINE_PATTERN = re.compile(r'Adapter\s*[-–—]\s*Version\s+([0-9]+(?:\.[0-9]+)+)', re.IGNORECASE)
SDK_ADAPTER_MISSING_PATTERN = re.compile(r'Adapter\s*[-–—]\s*MISSING\b', re.IGNORECASE)
IOS_ADAPTER_MISSING_PATTERN = re.compile(r'Adapter\s+\*+\s*MISSING\s*\*+', re.IGNORECASE)
SDK_VERIFICATION_PATTERN = re.compile(r'>{3,}\s*(.*?)\s*-\s*(VERIFIED|NOT VERIFIED)\b', re.IGNORECASE)
IOS_VERIFICATION_PATTERN = re.compile(r'IntegrationHelper\s+(.+?)\s+\*+\s*(NOT VERIFIED|VERIFIED)\s*\*+', re.IGNORECASE)
SDK_CLOUDX_ADAPTER_METADATA_PATTERN = re.compile(
    r'\[AdapterMetadataResolver\]\s+Discovered adapter metadata:\s*'
    r'network\s*=\s*([^,]+?)\s*,\s*'
    r'adapterVersion\s*=\s*([0-9]+(?:\.[0-9]+)+)',
    re.IGNORECASE,
)
SDK_CLOUDX_NATIVE_METADATA_PATTERN = re.compile(
    r'\bnetworkSdkVersion\s*=\s*([0-9]+(?:\.[0-9]+)+)',
    re.IGNORECASE,
)
SDK_CLOUDX_HTTP_METADATA_PATTERN = re.compile(r'\[CloudXHttpClient\]', re.IGNORECASE)
AUDIOMOB_OPEN_MEASUREMENT_SDK_PATTERN = re.compile(
    r'\bAudiomob\b.*?\bOpen\s+Measurement\s+started\s*'
    r'\(\s*SDK\s*:\s*v?(?P<version>[0-9]+(?:\.[0-9]+)+)\s*\)',
    re.IGNORECASE,
)
SDK_MAX_CORE_INITIALIZATION_PATTERN = re.compile(
    r'\[TaskInitializeSdk\]\s+AppLovin\s+SDK\s+'
    r'(?P<version>[0-9]+(?:\.[0-9]+)+)\s+initialization\s+succeeded\b',
    re.IGNORECASE,
)
SDK_MAX_CORE_VERSION_PATTERN = re.compile(
    r'\bAppLovin\s+SDK\b.*?\bVersion\s*:\s*'
    r'(?P<version>[0-9]+(?:\.[0-9]+)+)',
    re.IGNORECASE | re.DOTALL,
)
SDK_MAX_IOS_CORE_MARKER_PATTERN = re.compile(
    r'={3,}\s*AppLovin\s+SDK\s*={3,}',
    re.IGNORECASE,
)
SDK_MAX_HEALTH_EVENTS_PATTERN = re.compile(
    r'\[(?:AL)?HealthEventsReporter\].*?\bsignal_collection_success\b',
    re.IGNORECASE,
)
SDK_MAX_ADAPTER_VERSION_FIELD_PATTERN = re.compile(
    r'["\']?\badapter_version["\']?\s*(?:=|:)\s*["\']?'
    r'(?P<version>[0-9]+(?:\.[0-9]+)+)',
    re.IGNORECASE,
)
SDK_MAX_NETWORK_NAME_FIELD_PATTERN = re.compile(
    r'["\']?\bnetwork_name["\']?\s*(?:=|:)\s*["\']?'
    r'(?P<network>[A-Za-z0-9_./() -]+?)["\']?\s*(?:[,;\]}])',
    re.IGNORECASE,
)
SDK_MAX_IOS_RECORD_START_PATTERN = re.compile(
    r'^(?:'
    r'[A-Z][a-z]{2}\s+\d{1,2}\s+\d{2}:\d{2}:\d{2}(?:\.\d+)?'
    r'|\d{4}-\d{2}-\d{2}[ T]\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:Z|[+-]\d{2}:?\d{2})?'
    r'|\d{2}-\d{2}\s+\d{2}:\d{2}:\d{2}(?:\.\d+)?'
    r')\s+',
)

# Mapping tên hiển thị cho Callback
CALLBACK_DISPLAY_NAMES = {
    "LevelPlayInterstitialAdListener": "Interstitial",
    "LevelPlayBannerAdViewListener": "Banner",
    "LevelPlayRewardedAdListener": "Rewarded",
    "_OnImpressionDataReadyEvent": "Impression Data",
    "_OnLevelPlayImpressionDataReadyEvent": "LevelPlay Impression Data",
    "Receive Ironsource Impression Data LevelPlayImpressionData": "LevelPlayImpressionData",
    LEVELPLAY_IMPRESSION_DATA_MAPPER_KEYWORD: "LevelPlayImpressionData",
}

IOS_LEVELPLAY_CALLBACK_KEYS = {
    "[Ad,LevelPlay,Reward] LevelPlayRewardAdWrapper->_OnAdRewarded": "Reward _OnAdRewarded",
    "[Ad,LevelPlay,Reward] LevelPlayRewardAdWrapper->_OnAdClosed": "Reward _OnAdClosed",
    "[Ad,LevelPlay,Reward] LevelPlayRewardAdWrapper->_OnAdLoaded": "Reward _OnAdLoaded",
    "[Ad,LevelPlay,Reward] LevelPlayRewardAdWrapper->_OnAdClicked": "Reward _OnAdClicked",
    "[Ad,LevelPlay,Reward] LevelPlayRewardAdWrapper->OnADAdLoadFailed": "Reward OnADAdLoadFailed",
    "[Ad,LevelPlay,Interstitial] LevelPlayInterstitialAdWrapper->_OnAdLoaded": "Interstitial _OnAdLoaded",
    "[Ad,LevelPlay,Interstitial] LevelPlayInterstitialAdWrapper->_OnAdInfoChanged": "Interstitial _OnAdInfoChanged",
    "[Ad,LevelPlay,Interstitial] LevelPlayInterstitialAdWrapper->_OnAdDisplayed": "Interstitial _OnAdDisplayed",
    "[Ad,LevelPlay,Interstitial] LevelPlayInterstitialAdWrapper->_OnAdClosed": "Interstitial _OnAdClosed",
    "[Ad,LevelPlay,Interstitial] LevelPlayInterstitialAdWrapper->_OnAdClicked": "Interstitial _OnAdClicked",
    "[Ad,LevelPlay,Interstitial] LevelPlayInterstitialAdWrapper->OnADAdLoadFailed": "Interstitial OnADAdLoadFailed",
    "[Ad,LevelPlay,Banner] LevelPlayBannerAdService->_OnImpressionDataReady": "Banner _OnImpressionDataReady",
    "[Ad,LevelPlay,Banner] LevelPlayBannerWrapper->OnADAdDisplayed": "Banner OnADAdDisplayed",
    "[Ad,LevelPlay,Banner] LevelPlayBannerWrapper->OnADAdLoaded": "Banner OnADAdLoaded",
    "[Ad,LevelPlay,Banner] LevelPlayBannerWrapper->OnADAdClicked": "Banner OnADAdClicked",
    "[Ad,LevelPlay,Banner] LevelPlayBannerWrapper->OnADAdLoadFailed": "Banner OnADAdLoadFailed",
    "[Ad,LevelPlay,Mrec] LevelPlayMrecWrapper->_OnAdLoaded": "Mrec _OnAdLoaded",
    "[Ad,LevelPlay,Mrec,Aps] LevelPlayMrecAdService->_OnImpressionDataReady": "Mrec APS _OnImpressionDataReady",
    "[Ad,LevelPlay,Mrec] LevelPlayMrecWrapper->_OnAdDisplayed": "Mrec _OnAdDisplayed",
}

# --- Names saved on this computer only by builds (14) to (16); shown until they are shared ---
CUSTOM_DEVICE_NAMES_FILENAME = "device_names.json"
CUSTOM_DEVICE_NAME_MAX = 60
_custom_device_names_lock = threading.Lock()
_custom_device_names_cache = {"path": None, "devices": {}}


def _custom_device_names():
    """{device id: {"name", "platform"}} kept by older builds; a shared name wins over them."""
    path = os.path.join(_user_data_dir(), CUSTOM_DEVICE_NAMES_FILENAME)
    with _custom_device_names_lock:
        if _custom_device_names_cache["path"] != path:
            devices = {}
            try:
                with open(path, "r", encoding="utf-8") as handle:
                    raw = json.load(handle)
                for device_id, item in (raw.items() if isinstance(raw, dict) else ()):
                    if isinstance(item, dict) and item.get("platform") in ("android", "ios") and str(item.get("name") or "").strip():
                        devices[str(device_id)] = {"name": str(item["name"]).strip(), "platform": item["platform"]}
            except (OSError, ValueError):
                pass
            _custom_device_names_cache.update(path=path, devices=devices)
        return dict(_custom_device_names_cache["devices"])


def _save_custom_device_names(devices):
    path = os.path.join(_user_data_dir(), CUSTOM_DEVICE_NAMES_FILENAME)
    with _custom_device_names_lock:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        tmp_path = f"{path}.tmp"
        with open(tmp_path, "w", encoding="utf-8") as handle:
            json.dump(devices, handle, ensure_ascii=False, indent=2)
        os.replace(tmp_path, path)
        _custom_device_names_cache.update(path=path, devices=dict(devices))


def _custom_device_name(device_id):
    return (_custom_device_names().get(device_id) or {}).get("name", "")


def _forget_custom_device_name(device_id):
    devices = _custom_device_names()
    if devices.pop(device_id, None):
        _save_custom_device_names(devices)


# --- Device names shared by every computer, with the last copy kept for offline use ---
_shared_device_names_lock = threading.Lock()
_shared_device_names_cache = {"devices": None, "saves": 0}


def _sanitize_shared_device_names(raw):
    devices = {}
    items = raw.get("devices") if isinstance(raw, dict) else None
    for item in items if isinstance(items, list) else ():
        if not isinstance(item, dict) or item.get("platform") not in ("android", "ios"):
            continue
        name = " ".join(str(item.get("name") or "").split())
        device_id = str(item.get("id") or "").strip()
        if item["platform"] == "ios":
            device_id = _normalize_ios_udid(device_id)
        if device_id and name and not re.search(r"[<>&\"`]", name + device_id):
            devices[device_id] = {"name": name, "platform": item["platform"]}
    return devices


def _shared_device_names():
    """The shared names in memory; never waits for the network."""
    with _shared_device_names_lock:
        if _shared_device_names_cache["devices"] is None:
            devices = {}
            for folder in (_user_data_dir(), SCRIPT_DIR):
                try:
                    with open(os.path.join(folder, SHARED_DEVICE_NAMES_FILENAME), "r", encoding="utf-8") as handle:
                        devices = _sanitize_shared_device_names(json.load(handle))
                except (OSError, ValueError):
                    continue
                if devices:
                    break
            _shared_device_names_cache["devices"] = devices
        return _shared_device_names_cache["devices"]


def _use_shared_device_names(raw, devices):
    """Show this shared list now and keep a copy for offline use."""
    changed = devices != _shared_device_names()
    with _shared_device_names_lock:
        _shared_device_names_cache["devices"] = devices
    path = os.path.join(_user_data_dir(), SHARED_DEVICE_NAMES_FILENAME)
    if changed or not os.path.exists(path):
        try:
            os.makedirs(os.path.dirname(path), exist_ok=True)
            tmp_path = f"{path}.{threading.get_ident()}.tmp"
            with open(tmp_path, "w", encoding="utf-8") as handle:
                json.dump(raw, handle, ensure_ascii=False, indent=2)
            os.replace(tmp_path, path)
        except OSError as exc:
            logging.warning("Could not keep the shared device names: %s", exc)
    if changed:
        _refresh_connected_device_names()


def _shared_device_names_from_script(change=None):
    """Read the list from the script, or send one change; both answer with the whole list."""
    if change is None:
        response = requests.get(SHARED_DEVICE_NAMES_SCRIPT_URL, timeout=SHARED_DEVICE_NAMES_SCRIPT_TIMEOUT)
    else:
        response = requests.post(SHARED_DEVICE_NAMES_SCRIPT_URL, json=change, timeout=SHARED_DEVICE_NAMES_SCRIPT_TIMEOUT)
    response.raise_for_status()
    raw = response.json()
    if not isinstance(raw, dict):
        raise ValueError("unexpected answer")
    return raw


def _refresh_shared_device_names():
    """Read the newest shared list. True when it was read; otherwise the last list stays."""
    if SHARED_DEVICE_NAMES_SCRIPT_URL:
        saves = _shared_device_names_cache["saves"]
        try:
            raw = _shared_device_names_from_script()
            devices = _sanitize_shared_device_names(raw) if raw.get("ok") is True else {}
            if devices:
                # A name saved while this read was on its way is newer than this answer.
                if saves == _shared_device_names_cache["saves"]:
                    _use_shared_device_names(raw, devices)
                return True
            logging.warning("The shared device names script gave no list: %s", raw.get("error"))
        except Exception as exc:
            logging.warning("Failed to read the shared device names: %s", exc)
        if _shared_device_names():
            return False
    for base_url in SHARED_DEVICE_NAMES_REMOTE_URLS:
        try:
            response = requests.get(f"{base_url}?cache_bust={time.time_ns()}", timeout=8)
            response.raise_for_status()
            raw = response.json()
            devices = _sanitize_shared_device_names(raw)
        except Exception as exc:
            logging.warning("Failed to fetch shared device names from %s: %s", base_url, exc)
            continue
        if devices:
            _use_shared_device_names(raw, devices)
            return True
    return False


SHARED_DEVICE_NAMES_ERRORS = {
    "busy": "đang có máy khác lưu, thử lại sau vài giây.",
    "list_full": "danh sách chung đã đầy.",
    "invalid_name": "tên device không đúng.",
    "invalid_id": "Device ID không đúng.",
}


def _write_shared_device_name(change):
    """Save or delete one shared name for every computer. Returns an error text, "" when saved."""
    if not SHARED_DEVICE_NAMES_SCRIPT_URL:
        return "Bản này chưa có link lưu chung nên chưa lưu được."
    try:
        raw = _shared_device_names_from_script(change)
    except requests.exceptions.ReadTimeout:
        return "Google trả lời quá lâu, chưa chắc đã lưu. Mở lại popup để kiểm tra."
    except Exception as exc:
        logging.warning("Could not save the shared device name: %s", exc)
        return "Chưa lưu được: không kết nối được với danh sách chung. Kiểm tra mạng rồi thử lại."
    if raw.get("ok") is not True:
        return "Chưa lưu được: " + SHARED_DEVICE_NAMES_ERRORS.get(raw.get("error"), "danh sách chung báo lỗi, thử lại sau.")
    with _shared_device_names_lock:
        _shared_device_names_cache["saves"] += 1
    _use_shared_device_names(raw, _sanitize_shared_device_names(raw))
    return ""


def _shared_device_names_loop():
    while True:
        try:
            _refresh_shared_device_names()
        except Exception as exc:
            logging.warning("Shared device names refresh failed: %s", exc)
        time.sleep(SHARED_DEVICE_NAMES_REFRESH_SECONDS)


def _shared_device_name(device_id):
    return (_shared_device_names().get(device_id) or {}).get("name", "")


def _known_device_name(device_id):
    name = _shared_device_name(device_id) or _custom_device_name(device_id)
    if name or _shared_device_names():
        return name
    # The names in the code are only for a computer that never got the shared list.
    return DEVICE_NAMES.get(device_id) or IOS_DEVICE_NAMES.get(device_id) or ""


def get_device_name(device_id):
    return _known_device_name(device_id) or device_id

def get_ios_device_name(device_id):
    return _known_device_name(device_id) or "iOS Device"

def _short_device_id(device_id, length=8):
    if not device_id:
        return ""
    return f"{device_id[:length]}..."


def _game_code_for_package(package_id):
    package_id = (package_id or "").strip()
    return ANDROID_PACKAGE_GAME_CODES.get(package_id) or "Unknown"


def _get_android_foreground_package(device_id):
    commands = [
        [ADB_EXECUTABLE, "-s", device_id, "shell", "dumpsys", "window", "windows"],
        [ADB_EXECUTABLE, "-s", device_id, "shell", "dumpsys", "activity", "activities"],
    ]
    patterns = [
        r"mCurrentFocus=.*? ([A-Za-z0-9_\.]+)/[A-Za-z0-9_\.]+",
        r"mFocusedApp=.*? ([A-Za-z0-9_\.]+)/[A-Za-z0-9_\.]+",
        r"topResumedActivity:.*? ([A-Za-z0-9_\.]+)/[A-Za-z0-9_\.]+",
        r"ResumedActivity:.*? ([A-Za-z0-9_\.]+)/[A-Za-z0-9_\.]+",
        r"mResumedActivity:.*? ([A-Za-z0-9_\.]+)/[A-Za-z0-9_\.]+",
    ]
    for cmd in commands:
        try:
            result = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="ignore",
                creationflags=creation_flags,
                timeout=5,
            )
            output = result.stdout or ""
        except Exception:
            continue
        for pattern in patterns:
            match = re.search(pattern, output)
            if match:
                return match.group(1).strip()
    return ""


def _build_installation_id_payload(device_id):
    state = installation_id_state.get(device_id) or {}
    package_id = state.get("package_id", "")
    return {
        "device_id": device_id,
        "device_name": get_device_name(device_id),
        "platform": active_platform,
        "package_id": package_id,
        "game_code": state.get("game_code") or _game_code_for_package(package_id),
        "installation_id": state.get("installation_id", ""),
    }


def _emit_installation_id_state(device_id=None):
    with lock:
        if device_id:
            payload = _build_installation_id_payload(device_id)
        else:
            target_device_id = ""
            if installation_id_state:
                target_device_id = max(
                    installation_id_state.items(),
                    key=lambda item: item[1].get("updated_at", 0),
                )[0]
            elif connected_devices_info:
                target_device_id = connected_devices_info[0].get("id", "")
            payload = _build_installation_id_payload(target_device_id)
    socketio.emit("installation_id_status", payload)


def _update_installation_id_runtime(device_id, package_id="", installation_id="", force_emit=False):
    package_id = (package_id or "").strip()
    game_code = _game_code_for_package(package_id)
    changed = False
    with lock:
        state = dict(installation_id_state.get(device_id) or {})
        package_changed = state.get("package_id", "") != package_id
        if package_changed:
            state["package_id"] = package_id
            changed = True
        if state.get("game_code", "") != game_code:
            state["game_code"] = game_code
            changed = True
        if package_changed and state.get("installation_id", ""):
            state["installation_id"] = ""
            changed = True
        if installation_id and state.get("installation_id", "") != installation_id:
            state["installation_id"] = installation_id
            changed = True
        if changed or force_emit:
            state["updated_at"] = time.time()
            installation_id_state[device_id] = state
    if changed or force_emit:
        _emit_installation_id_state(device_id)
    if package_changed:
        _safe_runtime_call("SDK Check Crashlytics", _refresh_sdk_crashlytics_for_device, device_id)


def process_installation_id_log(line, device_id):
    if active_platform != "android":
        return
    installation_id = ""
    marker = "FirebaseInstallationIdPostInitHandler->_DebugInstallationId:"
    if marker in line:
        _, _, json_part = line.partition(marker)
        json_part = json_part.strip()
        if json_part:
            try:
                payload = json.loads(json_part)
            except Exception:
                payload = {}
            id_task = payload.get("idTask") or {}
            installation_id = str(id_task.get("idTask.Result") or "").strip()
    if not installation_id:
        plain_match = re.search(r"\bInstallations id\s+([A-Za-z0-9_-]+)", line)
        if plain_match:
            installation_id = plain_match.group(1).strip()
    if not installation_id:
        return
    package_id = _get_android_foreground_package(device_id)
    _update_installation_id_runtime(device_id, package_id=package_id, installation_id=installation_id, force_emit=True)


def android_installation_id_monitor():
    while True:
        time.sleep(2)
        if active_platform != "android":
            continue
        with lock:
            devices_snapshot = list(connected_devices_info)
        for device in devices_snapshot:
            device_id = device.get("id", "")
            if not device_id:
                continue
            try:
                package_id = _get_android_foreground_package(device_id)
            except Exception:
                continue
            if not package_id:
                continue
            _update_installation_id_runtime(device_id, package_id=package_id)

def _ios_log_reader_status(device_id):
    now = time.time()
    thread = active_ios_log_readers.get(device_id)
    proc = active_ios_log_processes.get(device_id)
    started_at = active_ios_log_started_at.get(device_id)
    last_seen = active_ios_log_last_seen.get(device_id)

    if not thread:
        return "log reader: starting"
    if thread and not thread.is_alive():
        return "log reader: stopped"
    if proc and proc.poll() is not None:
        return f"log reader: exited {proc.poll()}"
    if last_seen and now - last_seen <= 10:
        return "log OK"
    if started_at and now - started_at <= IOS_LOG_STALL_TIMEOUT_SECONDS:
        return "waiting logs"
    if last_seen:
        return f"no logs {int(now - last_seen)}s"
    return "waiting logs"

def _ios_log_reader_color_class(status):
    status_text = (status or "").lower()
    if "log ok" in status_text:
        return "text-green-600"
    if "waiting" in status_text or "starting" in status_text or "restarting" in status_text:
        return "text-orange-500"
    return "text-red-600"

def _make_device_info(device_id, platform):
    if platform == "ios":
        name = get_ios_device_name(device_id)
        log_status = _ios_log_reader_status(device_id)
        return {
            "id": device_id,
            "name": name,
            "platform": "ios",
            "log_status": log_status,
            "status_class": _ios_log_reader_color_class(log_status),
            "display_name": f"{name} ({_short_device_id(device_id)}) - {log_status}",
        }
    return {
        "id": device_id,
        "name": get_device_name(device_id),
        "platform": "android",
        "display_name": f"{device_id} - {get_device_name(device_id)}",
    }

def _resolve_ios_tool(name):
    candidates = [
        shutil.which(name),
        os.path.join(os.path.expanduser("~/homebrew/bin"), name),
        os.path.join(os.path.expanduser("~/.homebrew/bin"), name),
        os.path.join(os.path.expanduser("~/Homebrew/bin"), name),
        os.path.join(os.path.expanduser("~/Library/Python/3.12/bin"), name),
        os.path.join(os.path.expanduser("~/Library/Python/3.11/bin"), name),
        os.path.join(os.path.expanduser("~/Library/Python/3.10/bin"), name),
        os.path.join("/opt/homebrew/bin", name),
        os.path.join("/usr/local/bin", name),
        os.path.join("/usr/bin", name),
        os.path.join("/usr/sbin", name),
    ]
    for candidate in candidates:
        if candidate and os.path.exists(candidate) and os.access(candidate, os.X_OK):
            return candidate
    return None

def _normalize_ios_udid(value):
    if not value:
        return ""
    cleaned = re.sub(r'[^0-9A-Fa-f]', '', str(value)).upper()
    if len(cleaned) == 24:
        return f"{cleaned[:8]}-{cleaned[8:]}"
    if len(cleaned) == 40:
        return cleaned.lower()
    return str(value).strip()

def _adb_id_is_wifi(device_id):
    """An ADB device connected over Wi-Fi ("192.168.1.5:5555", "adb-..._adb-tls-connect._tcp").

    This application uses USB only. Emulators ("emulator-5554", "127.0.0.1:5555") are local.
    """
    device_id = str(device_id or "").strip()
    if "._tcp" in device_id:
        return True
    host, separator, port = device_id.rpartition(":")
    return bool(separator) and port.isdigit() and host.casefold() not in ("127.0.0.1", "localhost", "[::1]")


def _tidevice_row_is_usb(line):
    """The ConnType column (last) of a `tidevice list` row is USB.

    Python 3.12+ prints it as "ConnectionType.USB"; Python 3.11 and older print
    the value, "usb".  Network-paired rows ("...NETWORK" / "network") never match.
    """
    parts = str(line or "").split()
    return bool(parts) and parts[-1].casefold() in ("connectiontype.usb", "usb")


def _list_ios_device_ids():
    ids = []
    tidevice = _resolve_ios_tool("tidevice")
    if tidevice:
        try:
            # UTF-8 both ways: on Windows a device name such as "iPhone của Trúc"
            # otherwise breaks tidevice's own print or our decode, and the list comes back empty.
            output = subprocess.run(
                [tidevice, "list"],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                env={**os.environ, "PYTHONIOENCODING": "utf-8", "PYTHONUTF8": "1"},
                timeout=8,
                creationflags=creation_flags,
            ).stdout or ""
            for line in output.splitlines():
                match = re.search(r'\b([0-9A-Fa-f]{8}-[0-9A-Fa-f]{16}|[0-9A-Fa-f]{24}|[0-9A-Fa-f]{40})\b', line)
                if not match:
                    continue
                if _tidevice_row_is_usb(line):
                    ids.append(_normalize_ios_udid(match.group(1)))
        except Exception:
            pass

        # This application intentionally supports iOS over USB only. A
        # network-paired row from tidevice must never create a reader or show
        # up as a connected device.
        seen = set()
        unique_ids = []
        for device_id in ids:
            if device_id not in seen:
                seen.add(device_id)
                unique_ids.append(device_id)
        return unique_ids

    # On macOS, use the USB inventory before any generic libimobiledevice
    # fallback. This keeps network-paired devices out even when tidevice is
    # not installed. Do not fall through to xcrun: it can include network
    # paired devices in its device list.
    system_profiler = _resolve_ios_tool("system_profiler")
    if system_profiler:
        try:
            output = subprocess.run(
                [system_profiler, "SPUSBDataType"],
                capture_output=True,
                text=True,
                timeout=8,
                creationflags=creation_flags,
            ).stdout
            in_ios_block = False
            for line in output.splitlines():
                stripped = line.strip()
                if stripped in {"iPhone:", "iPad:", "iPod:"}:
                    in_ios_block = True
                    continue
                if in_ios_block and stripped.startswith("Serial Number:"):
                    ids.append(_normalize_ios_udid(stripped.split(":", 1)[1].strip()))
                    in_ios_block = False
                elif in_ios_block and stripped.endswith(":") and stripped not in {"iPhone:", "iPad:", "iPod:"}:
                    in_ios_block = False
        except Exception:
            pass

        seen = set()
        unique_ids = []
        for device_id in ids:
            if device_id not in seen:
                seen.add(device_id)
                unique_ids.append(device_id)
        return unique_ids

    idevice_id = _resolve_ios_tool("idevice_id")
    if idevice_id:
        try:
            output = subprocess.run(
                [idevice_id, "-l"],
                capture_output=True,
                text=True,
                timeout=5,
                creationflags=creation_flags,
            ).stdout
            ids.extend([_normalize_ios_udid(line.strip()) for line in output.splitlines() if line.strip()])
        except Exception:
            pass

    # Without `tidevice`, `idevice_id` is still our best live-device fallback.
    if idevice_id:
        seen = set()
        unique_ids = []
        for device_id in ids:
            if device_id not in seen:
                seen.add(device_id)
                unique_ids.append(device_id)
        return unique_ids

    seen = set()
    unique_ids = []
    for device_id in ids:
        if device_id not in seen:
            seen.add(device_id)
            unique_ids.append(device_id)
    return unique_ids


def _ios_reader_recently_active(device_id, now, window=IOS_LOG_HEALTHY_SECONDS):
    """True when the reader process is alive and delivered data within `window` seconds."""
    proc = active_ios_log_processes.get(device_id)
    last_seen = active_ios_log_last_seen.get(device_id)
    if proc is None or proc.poll() is not None or not last_seen:
        return False
    return now - last_seen < window


def _observe_ios_device_ids(now=None):
    """Device discovery, skipped (cached) while every reader is streaming."""
    now = time.time() if now is None else now
    with lock:
        readers = set(active_ios_log_readers)
        healthy = bool(readers) and all(_ios_reader_recently_active(did, now, window=10) for did in readers)
        cached = set(ios_discovery_cache["ids"])
        fresh = now - ios_discovery_cache["at"] < IOS_DISCOVERY_SLOW_INTERVAL_SECONDS
    if healthy and fresh and readers <= cached:
        return cached
    ids = set(_list_ios_device_ids())
    with lock:
        ios_discovery_cache["at"] = now
        ios_discovery_cache["ids"] = set(ids)
    return ids


def _ios_readers_to_stop(observed_ids, now):
    """Decide which iOS readers to stop. Call under `lock`.

    Returns (readers_to_stop as [(device_id, reason)], stale_reader_ids).
    - dead: the thread or process exited;
    - missing from discovery: absent beyond the grace polls AND no data for
      IOS_LOG_HEALTHY_SECONDS (a streaming reader survives discovery misses);
    - stalled: the phone is still connected but the alive reader sent nothing
      for IOS_LOG_STALL_RESTART_SECONDS; the device manager starts a new one.
    """
    readers_to_stop = []
    active_reader_ids = set(active_ios_log_readers) | set(active_ios_log_processes)
    stale_reader_ids = {
        did for did in (active_reader_ids - observed_ids)
        if ios_device_missing_polls.get(did, 0) > IOS_DEVICE_MISSING_GRACE_POLLS
        and not _ios_reader_recently_active(did, now)
    }
    for did in sorted(stale_reader_ids):
        readers_to_stop.append((did, 'missing from discovery'))
    # A reader can disappear from the thread map while its process is still
    # alive. Treat that process as orphaned; otherwise the next pass may
    # start a second stream for the same device and duplicate the old buffer.
    for did in sorted(set(active_ios_log_processes) - set(active_ios_log_readers)):
        if did not in stale_reader_ids:
            readers_to_stop.append((did, 'orphan process'))
    for did in list(active_ios_log_readers.keys()):
        if did in stale_reader_ids:
            continue
        proc = active_ios_log_processes.get(did)
        thread = active_ios_log_readers.get(did)
        started_at = active_ios_log_started_at.get(did, now)
        last_seen = active_ios_log_last_seen.get(did, started_at)
        is_dead = (thread and not thread.is_alive()) or (proc and proc.poll() is not None)
        if is_dead:
            readers_to_stop.append((did, 'dead'))
        elif (proc is not None and did in observed_ids
              and now - started_at >= IOS_LOG_STALL_RESTART_SECONDS
              and now - last_seen >= IOS_LOG_STALL_RESTART_SECONDS):
            readers_to_stop.append((did, f'stalled: no logs for {int(now - last_seen)}s'))
    return readers_to_stop, stale_reader_ids


def _stabilize_ios_device_ids(observed_ids, known_ids):
    """Debounce transient empty iOS discovery results.

    ``tidevice list`` is a live usbmux query and can return no rows while its
    service is reconnecting. The device manager calls this under ``lock``;
    keeping the state here lets a single failed poll leave the active reader
    alone while a genuinely disconnected device is still removed after the
    grace window.
    """
    observed = {str(device_id).strip() for device_id in (observed_ids or set()) if str(device_id).strip()}
    known = {str(device_id).strip() for device_id in (known_ids or set()) if str(device_id).strip()}
    stable = set(observed)

    for device_id in observed:
        ios_device_missing_polls.pop(device_id, None)

    for device_id in known - observed:
        misses = ios_device_missing_polls.get(device_id, 0) + 1
        # Keep the miss count after the grace window so the device manager can
        # stop a stale syslog reader instead of re-adding it forever below.
        ios_device_missing_polls[device_id] = misses
        if misses <= IOS_DEVICE_MISSING_GRACE_POLLS:
            stable.add(device_id)

    return stable

def _ios_device_status_message():
    if _resolve_ios_tool("idevice_id") or _resolve_ios_tool("tidevice") or _resolve_ios_tool("system_profiler"):
        return "Waiting... (iOS: connect a trusted USB device)"
    return "Waiting... (iOS: install libimobiledevice/idevice_id or connect a trusted USB device)"

# --- iOS: read logs like macOS Console (os_trace_relay) ---
# tidevice/idevicesyslog read syslog_relay, which iOS fills with Default,
# Error and Fault messages only.  os_trace_relay (what Console uses) also
# carries Info and Debug, e.g. AppMetrica "AMAEventLogger ... Client event is
# received".  The bridge keeps every Default+ line (so all tabs see the same
# logs as before) and adds the Info/Debug lines written by the app's own
# code (images inside the app bundle), printed in the tidevice line format.
# Off by default; the "iOS Console log" button in Package Logcat turns it on.
IOS_OS_TRACE_BRIDGE_MARKER = "eventinspector-ios-os-trace"
IOS_OS_TRACE_BRIDGE_SOURCE = r'''# eventinspector-ios-os-trace
import asyncio, os, sys
from pymobiledevice3.lockdown import create_using_usbmux
from pymobiledevice3.services.os_trace import OsTraceService
LEVELS = {0: "Notice", 1: "Info", 2: "Debug", 3: "Notice", 0x10: "Error", 0x11: "Fault"}
async def main(udid):
    lockdown = await create_using_usbmux(serial=udid, connection_type="USB")
    try:
        host = str((lockdown.all_values or {}).get("DeviceName") or "iPhone")
    except Exception:
        host = "iPhone"
    host = "-".join(host.split()) or "iPhone"
    out = sys.stdout
    async for e in OsTraceService(lockdown).syslog():
        level = int(e.level)
        image_path = e.image_name or ""
        if level in (1, 2) and "/Bundle/Application/" not in image_path:
            continue
        proc = os.path.basename(e.filename or "") or "?"
        image = os.path.basename(image_path) or proc
        head = f"{proc}[{e.pid}]" if image == proc else f"{proc}({image})[{e.pid}]"
        ts = e.timestamp
        out.write(f"{ts:%b} {ts.day:2d} {ts:%H:%M:%S} {host} {head} <{LEVELS.get(level, 'Notice')}>: {e.message}\n")
        out.flush()
asyncio.run(main(sys.argv[1]))
'''
# The normal reader: the same syslog_relay data as tidevice, over the USB cable only.
# tidevice decodes each network packet on its own (a character cut between two packets
# ends it), keeps running silently after the iPhone closes the stream, and may use
# Wi-Fi when the cable is out. This bridge copies the bytes as they are and exits
# when the stream closes, so the device manager starts a new one at once.
IOS_USB_RELAY_BRIDGE_MARKER = "eventinspector-ios-usb-relay"
IOS_USB_RELAY_BRIDGE_SOURCE = r'''# eventinspector-ios-usb-relay
import asyncio, sys
from pymobiledevice3.lockdown import create_using_usbmux
from pymobiledevice3.services.syslog import SyslogService
async def main(udid):
    lockdown = await create_using_usbmux(serial=udid, connection_type="USB")
    relay = SyslogService(lockdown)
    await relay.connect()
    out = sys.stdout.buffer
    while True:
        chunk = await relay.service.recv_any(65536)
        if not chunk:
            return
        out.write(chunk)
        out.flush()
asyncio.run(main(sys.argv[1]))
'''
# Devices where the USB relay bridge gave no logs: read them with tidevice.
ios_usb_relay_failed_devices = set()
# Devices where the os_trace bridge gave no logs: read them with tidevice
# until the mode is switched again or the app restarts.
ios_os_trace_failed_devices = set()


def _ios_os_trace_enabled():
    return bool(_load_ui_settings().get("ios_os_trace", False))


def _resolve_ios_syslog_command(device_id):
    if _ios_os_trace_enabled() and device_id not in ios_os_trace_failed_devices:
        python = _perf_ios_python()
        if python:
            return [python, "-u", "-c", IOS_OS_TRACE_BRIDGE_SOURCE, device_id]
    if device_id not in ios_usb_relay_failed_devices:
        python = _perf_ios_python()
        if python:
            return [python, "-u", "-c", IOS_USB_RELAY_BRIDGE_SOURCE, device_id]
    # Without pymobiledevice3: tidevice. Discovery has already restricted the
    # device ID to a physical USB transport.
    tidevice = _resolve_ios_tool("tidevice")
    if tidevice:
        return [tidevice, "-u", device_id, "syslog"]
    idevicesyslog = _resolve_ios_tool("idevicesyslog")
    if idevicesyslog:
        return [idevicesyslog, "-u", device_id]
    return None

def _normalize_ios_log_line(raw_line, device_id):
    raw = (raw_line or "").rstrip("\n")
    message = raw.strip()
    tag = ""

    tag_match = re.search(r'\b([A-Za-z0-9_.\-/\[\],]+)\s*[:：]\s*(.*)$', message)
    if tag_match:
        tag = tag_match.group(1).strip()
        message = tag_match.group(2).strip() or message

    return {
        "device_id": device_id,
        "device_name": get_ios_device_name(device_id),
        "tag": tag,
        "message": message,
        "raw_log": raw,
        "platform": "ios",
    }


IOS_LOG_TIMESTAMP_PATTERN = (
    r'(?:'
    r'[A-Z][a-z]{2}\s+\d{1,2}\s+\d{2}:\d{2}:\d{2}(?:\.\d+)?'
    r'|\d{4}-\d{2}-\d{2}[ T]\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:Z|[+-]\d{2}:?\d{2})?'
    r'|\d{2}-\d{2}\s+\d{2}:\d{2}:\d{2}(?:\.\d+)?'
    r')'
)
IOS_LOG_RECORD_START_PATTERN = re.compile(
    rf'^{IOS_LOG_TIMESTAMP_PATTERN}\s+',
)
IOS_LOG_TIMESTAMP_CAPTURE_PATTERN = re.compile(
    rf'^(?P<timestamp>{IOS_LOG_TIMESTAMP_PATTERN})\s+',
)

def _normalize_sdk_search_text(text):
    if text is None:
        return ""
    normalized = str(text).lower()
    normalized = normalized.replace("–", "-").replace("—", "-").replace("−", "-")
    normalized = normalized.replace('"', '').replace("'", '')
    normalized = re.sub(r'\s+', ' ', normalized)
    return normalized.strip()

def _normalize_sdk_search_compact(text):
    return re.sub(r'[^a-z0-9]+', '', _normalize_sdk_search_text(text))


def _extract_first_sdk_version(line, patterns):
    for pattern in patterns:
        match = re.search(pattern, line, re.IGNORECASE)
        if match:
            return match.group(1)
    return ""


def _normalize_sdk_network_name(name):
    if not name:
        return ""
    normalized = str(name).lower()
    normalized = normalized.replace("&", "and")
    normalized = re.sub(r'[^a-z0-9]+', '', normalized)
    return normalized


SDK_NETWORK_ALIASES = {
    "bigo": "bigoads",
    "fyber": "digitalturbinefyber",
    "digitalturbine": "digitalturbinefyber",
    "liftoff": "liftoffmonetizationvungle",
    "liftoffmonetization": "liftoffmonetizationvungle",
    "liftoffmonetize": "liftoffmonetizationvungle",
    "vungle": "liftoffmonetizationvungle",
    "google": "googleadmobandadmanager",
    "admob": "googleadmobandadmanager",
    "googleadmanager": "googleadmobandadmanager",
    "line": "lineads",
    "lineadsfivead": "lineads",
    "mytarget": "mytargetvkads",
    "vkads": "mytargetvkads",
    "pubmatic": "pubmaticopenwrap",
    "openwrap": "pubmaticopenwrap",
    "verve": "vervepubnative",
    "pubnative": "vervepubnative",
    "unity": "unityads",
    "meta": "metaaudiencenetwork",
    "facebook": "facebooksdk",
}

SDK_BASE_NETWORK_ALIASES = {
    "levelplay": "ironsource",
    "levelplayironsource": "ironsource",
}


def _sdk_base_match_network(name):
    """Match standard SDK labels while keeping a trailing ``- MAX`` distinct."""
    base_name = re.sub(r'^\s*max\s*/\s*', '', str(name or ''), flags=re.IGNORECASE).strip()
    normalized = _normalize_sdk_network_name(base_name)
    return SDK_BASE_NETWORK_ALIASES.get(
        normalized,
        SDK_NETWORK_ALIASES.get(normalized, normalized),
    )

CLOUDX_NETWORK_ALIASES = {
    "digitalturbine": "digitalturbinefyber",
    "fyber": "digitalturbinefyber",
    "liftoff": "liftoffmonetizationvungle",
    "liftoffmonetization": "liftoffmonetizationvungle",
    "liftoffmonetize": "liftoffmonetizationvungle",
    "vungle": "liftoffmonetizationvungle",
    "meta": "metaaudiencenetwork",
    "facebook": "metaaudiencenetwork",
    "unity": "unityads",
    "verve": "vervepubnative",
    "pubnative": "vervepubnative",
}


def _is_cloudx_sdk_network(name):
    return bool(re.search(r'\s*-\s*cloudx\s*$', str(name or ''), re.IGNORECASE))


def _cloudx_sdk_match_network(name):
    base_name = re.sub(r'\s*-\s*cloudx\s*$', '', str(name or ''), flags=re.IGNORECASE).strip()
    normalized = _normalize_sdk_network_name(base_name)
    return CLOUDX_NETWORK_ALIASES.get(normalized, normalized)


MAX_SDK_NETWORK_ALIASES = {
    "maxapplovin": "maxapplovin",
    "applovin": "maxapplovin",
    "applovinnetwork": "maxapplovin",
    "levelplay": "levelplayironsource",
    "levelplaynetwork": "levelplayironsource",
    "ironsource": "levelplayironsource",
    "ironsourcenetwork": "levelplayironsource",
    "bigo": "bigoads",
    "bigonetwork": "bigoads",
    "bigoadsnetwork": "bigoads",
    "digitalturbine": "digitalturbinefyber",
    "digitalturbinenetwork": "digitalturbinefyber",
    "dtexchange": "digitalturbinefyber",
    "dtexchangenetwork": "digitalturbinefyber",
    "fyber": "digitalturbinefyber",
    "fybernetwork": "digitalturbinefyber",
    "google": "googleadmobandadmanager",
    "googlenetwork": "googleadmobandadmanager",
    "admob": "googleadmobandadmanager",
    "admobnetwork": "googleadmobandadmanager",
    "googleadmob": "googleadmobandadmanager",
    "googleadmobnetwork": "googleadmobandadmanager",
    "googleadmanager": "googleadmobandadmanager",
    "googleadmanagernetwork": "googleadmobandadmanager",
    "facebook": "metaaudiencenetwork",
    "facebooknetwork": "metaaudiencenetwork",
    "meta": "metaaudiencenetwork",
    "metanetwork": "metaaudiencenetwork",
    "line": "lineads",
    "linenetwork": "lineads",
    "lineadsnetwork": "lineads",
    "lineadsfivead": "lineads",
    "liftoff": "liftoffmonetizationvungle",
    "liftoffnetwork": "liftoffmonetizationvungle",
    "liftoffmonetization": "liftoffmonetizationvungle",
    "liftoffmonetizationnetwork": "liftoffmonetizationvungle",
    "vungle": "liftoffmonetizationvungle",
    "vunglenetwork": "liftoffmonetizationvungle",
    "pangle": "pangletiktok",
    "panglenetwork": "pangletiktok",
    "tiktok": "pangletiktok",
    "tiktoknetwork": "pangletiktok",
    "bytedance": "pangletiktok",
    "bytedancenetwork": "pangletiktok",
    "pubmatic": "pubmaticopenwrap",
    "pubmaticnetwork": "pubmaticopenwrap",
    "openwrap": "pubmaticopenwrap",
    "openwrapnetwork": "pubmaticopenwrap",
    "unity": "unityads",
    "unityads": "unityads",
    "unityadsnetwork": "unityads",
    "verve": "vervepubnative",
    "vervenetwork": "vervepubnative",
    "pubnative": "vervepubnative",
    "pubnativenetwork": "vervepubnative",
    "mintegralnetwork": "mintegral",
    "inmobinetwork": "inmobi",
    "chartboostnetwork": "chartboost",
    "mobilefusenetwork": "mobilefuse",
    "moloconetwork": "moloco",
    "ogurynetwork": "ogury",
    "ogurypresage": "ogury",
    "ogurypresagenetwork": "ogury",
    "yandexnetwork": "yandex",
    "ysonetwork": "yso",
    "ascendxnetwork": "ascendx",
    "yeahmobi": "yeahmobimaticoo",
    "yeahmobinetwork": "yeahmobimaticoo",
    "maticoo": "yeahmobimaticoo",
    "maticoonetwork": "yeahmobimaticoo",
    "taurusxnetwork": "taurusx",
    "prado": "prado",
    "pradonetwork": "prado",
}


def _is_max_sdk_network(name):
    return bool(re.search(r'\s*-\s*max\s*$', str(name or ''), re.IGNORECASE))


def _max_sdk_base_name(name):
    return re.sub(r'\s*-\s*max\s*$', '', str(name or ''), flags=re.IGNORECASE).strip()


def _max_sdk_match_network(name):
    normalized = _normalize_sdk_network_name(_max_sdk_base_name(name))
    if normalized in MAX_SDK_NETWORK_ALIASES:
        return MAX_SDK_NETWORK_ALIASES[normalized]
    if normalized.endswith("network") and normalized[:-7] in MAX_SDK_NETWORK_ALIASES:
        return MAX_SDK_NETWORK_ALIASES[normalized[:-7]]
    return normalized


def _max_sdk_network_variants(name):
    normalized = _normalize_sdk_network_name(_max_sdk_base_name(name))
    if not normalized:
        return set()
    variants = {normalized}
    for variant in tuple(variants):
        for suffix in ("nativenetwork", "nativebidding", "bidding", "network"):
            if variant.endswith(suffix) and len(variant) > len(suffix):
                variants.add(variant[:-len(suffix)])
        if variant.endswith("presage") and len(variant) > len("presage"):
            variants.add(variant[:-len("presage")])
    for variant in tuple(variants):
        canonical = MAX_SDK_NETWORK_ALIASES.get(variant)
        if canonical:
            variants.add(canonical)
    return {variant for variant in variants if variant}


def _match_cloudx_sdk_expected_key(actual_name):
    actual_normalized = _normalize_sdk_network_name(actual_name)
    if not actual_normalized:
        return ''
    actual_match_network = CLOUDX_NETWORK_ALIASES.get(actual_normalized, actual_normalized)
    matches = [
        key for key, expected in sdk_check_expected_map.items()
        if expected.get('source') == 'cloudx'
        and expected.get('match_network') == actual_match_network
    ]
    return matches[0] if len(matches) == 1 else ''


def _match_max_sdk_expected_key(actual_name):
    actual_variants = _max_sdk_network_variants(actual_name)
    if not actual_variants:
        return ""

    expected_items = [
        (key, expected)
        for key, expected in sdk_check_expected_map.items()
        if expected.get("source") == "max" or _is_max_sdk_network(expected.get("display_name"))
    ]
    exact_matches = []
    for key, expected in expected_items:
        expected_variants = _max_sdk_network_variants(expected.get("display_name") or key)
        if actual_variants.intersection(expected_variants):
            exact_matches.append(key)
    if len(exact_matches) == 1:
        return exact_matches[0]

    fuzzy_matches = []
    for key, expected in expected_items:
        expected_variants = _max_sdk_network_variants(expected.get("display_name") or key)
        if any(
            len(actual_variant) >= 4
            and len(expected_variant) >= 4
            and (actual_variant in expected_variant or expected_variant in actual_variant)
            for actual_variant in actual_variants
            for expected_variant in expected_variants
        ):
            fuzzy_matches.append(key)
    return fuzzy_matches[0] if len(fuzzy_matches) == 1 else ""


def _match_sdk_expected_key(actual_name):
    actual_norm = _normalize_sdk_network_name(actual_name)
    if not actual_norm:
        return ""

    if _is_max_sdk_network(actual_name):
        return _match_max_sdk_expected_key(actual_name)

    is_cloudx = _is_cloudx_sdk_network(actual_name)
    expected_source = "cloudx" if is_cloudx else ""
    expected_items = [
        (key, expected)
        for key, expected in sdk_check_expected_map.items()
        if (expected.get("source") or "") == expected_source
    ]
    if not is_cloudx:
        expected_items = [
            (key, expected)
            for key, expected in sdk_check_expected_map.items()
            if (expected.get("source") or "") != "cloudx"
        ]

    if actual_norm in {key for key, _ in expected_items}:
        return actual_norm

    actual_match = (
        _cloudx_sdk_match_network(actual_name)
        if is_cloudx
        else _sdk_base_match_network(actual_name)
    )
    canonical_matches = []
    for key, expected in expected_items:
        expected_name = expected.get("display_name") or key
        expected_match = (
            _cloudx_sdk_match_network(expected_name)
            if is_cloudx
            else _sdk_base_match_network(expected_name)
        )
        if expected_match == actual_match:
            canonical_matches.append(key)
    if len(canonical_matches) == 1:
        return canonical_matches[0]

    matches = []
    for key, _ in expected_items:
        if actual_norm in key or key in actual_norm:
            matches.append(key)
    if len(matches) == 1:
        return matches[0]
    return ""


def _extract_sdk_comparable_version(value, expected_value=""):
    if value is None:
        return ""
    text = str(value).strip()
    if not text:
        return ""
    match = re.search(r'(\d+(?:\.\d+)+)', text)
    if not match:
        return text
    version = match.group(1)
    expected_text = str(expected_value or "").strip()
    expected_match = re.search(r'(\d+(?:\.\d+)+)', expected_text)
    if expected_match:
        expected_parts = expected_match.group(1).split('.')
        version_parts = version.split('.')
        if len(version_parts) >= len(expected_parts):
            return '.'.join(version_parts[:len(expected_parts)])
    return version


def _sdk_result_status(actual_value, expected_value):
    actual_text = str(actual_value or "").strip()
    expected_text = str(expected_value or "").strip()
    if not expected_text:
        return "FOUND" if actual_text and actual_text.upper() not in {"NOT FOUND", "MISSING"} else "NOT_FOUND"
    if not actual_text or actual_text.upper() in {"NOT FOUND", "MISSING"}:
        if expected_text.casefold() == "removed":
            return "PASSED"
        return "FAILED"
    actual_compare = _extract_sdk_comparable_version(actual_text)
    expected_compare = _extract_sdk_comparable_version(expected_text)
    if expected_compare:
        actual_parts = actual_compare.split(".")
        expected_parts = expected_compare.split(".")
        if actual_parts and expected_parts:
            compare_len = min(len(actual_parts), len(expected_parts))
            if compare_len >= 3 and actual_parts[:compare_len] == expected_parts[:compare_len]:
                return "PASSED"
        return "PASSED" if actual_compare == expected_compare else "FAILED"
    return "FOUND"

def _is_sdk_input_header_line(line):
    cols = [
        _normalize_sdk_network_name(col.strip().strip('"').strip("'"))
        for col in re.split(r'\t+|\s{2,}', str(line or "").strip())
        if col.strip()
    ]
    return bool(cols) and cols[0] in {"adsnetwork", "network", "name"} and any(col in {"adapter", "sdk"} for col in cols[1:])

def _parse_sdk_expected_line(line):
    raw = (line or "").strip()
    if not raw:
        return None
    if _is_sdk_input_header_line(raw):
        return None

    if "\t" in raw:
        cols = [col.strip() for col in raw.split("\t")]
        if not cols or not cols[0]:
            return None
        source = "cloudx" if _is_cloudx_sdk_network(cols[0]) else ("max" if _is_max_sdk_network(cols[0]) else "")
        return {
            "network": cols[0],
            "adapter": cols[1] if len(cols) > 1 else "",
            "sdk": cols[2] if len(cols) > 2 else "",
            "log_search": cols[3] if len(cols) > 3 else "",
            "source": source,
            "match_network": (
                _cloudx_sdk_match_network(cols[0])
                if source == "cloudx"
                else (_max_sdk_match_network(cols[0]) if source == "max" else "")
            ),
        }

    version_matches = list(re.finditer(r'\b\d+(?:\.\d+)+\b', raw))
    if not version_matches:
        if _is_cloudx_sdk_network(raw) or _is_max_sdk_network(raw):
            source = "cloudx" if _is_cloudx_sdk_network(raw) else "max"
            return {
                "network": raw,
                "adapter": "",
                "sdk": "",
                "log_search": "",
                "source": source,
                "match_network": (
                    _cloudx_sdk_match_network(raw)
                    if source == "cloudx"
                    else _max_sdk_match_network(raw)
                ),
            }
        return None

    network = raw[:version_matches[0].start()].strip(" -–—\t")
    if not network:
        return None

    versions = [m.group(0) for m in version_matches]
    adapter = ""
    sdk = ""
    if len(versions) >= 2:
        adapter, sdk = versions[0], versions[1]
    else:
        expected_key = _normalize_sdk_network_name(network)
        if expected_key in {"appmetrica", "firebasecrashlytics"}:
            sdk = versions[0]
        else:
            adapter = versions[0]

    return {
        "network": network,
        "adapter": adapter,
        "sdk": sdk,
        "log_search": "",
        "source": (
            "cloudx"
            if _is_cloudx_sdk_network(network)
            else ("max" if _is_max_sdk_network(network) else "")
        ),
        "match_network": (
            _cloudx_sdk_match_network(network)
            if _is_cloudx_sdk_network(network)
            else (_max_sdk_match_network(network) if _is_max_sdk_network(network) else "")
        ),
    }

def _extract_sdk_search_pattern(line):
    match = re.search(r'"search_pattern"\s*:\s*(.+)$', line or "", re.IGNORECASE)
    if not match:
        return ""
    pattern = match.group(1).strip().rstrip(",")
    if (pattern.startswith('"') and pattern.endswith('"')) or (pattern.startswith("'") and pattern.endswith("'")):
        pattern = pattern[1:-1]
    else:
        pattern = pattern.strip('"').strip("'")
    return pattern.strip()

def _parse_sdk_search_pattern_line(line, current_label=""):
    pattern = _extract_sdk_search_pattern(line)
    if not pattern:
        return None

    prefix = line[:re.search(r'"search_pattern"\s*:', line, re.IGNORECASE).start()].rstrip(", ").strip().strip('"').strip("'")
    version_match = re.search(r'\b\d+(?:\.\d+)+\b', prefix)
    if version_match:
        name_part = prefix[:version_match.start()].strip(" -–—\t")
        version = version_match.group(0)
    else:
        name_part = prefix or current_label or pattern
        version_match = re.search(r'\b\d+(?:\.\d+)+\b', pattern)
        version = version_match.group(0) if version_match else ""

    network = current_label or name_part or pattern
    name_norm = _normalize_sdk_network_name(name_part)
    network_norm = _normalize_sdk_network_name(network)

    field = "adapter"
    if name_norm in {"sdk", "sdkversion"} or "sdkversion" in name_norm:
        field = "sdk"
    elif network_norm.startswith("firebase") or network_norm in {"appmetrica"}:
        field = "sdk"
    elif network_norm == "adquality":
        field = "both"
    elif name_norm in {"unity", "plugin", "pluginversion"}:
        field = "adapter"

    return {
        "network": network,
        "display_name": network,
        "version_label": name_part or network,
        "version": version,
        "field": field,
        "search_pattern": pattern,
        "search_pattern_normalized": _normalize_sdk_search_text(pattern),
        "search_pattern_compact": _normalize_sdk_search_compact(pattern),
        "source": "cloudx" if _is_cloudx_sdk_network(network) else "",
        "match_network": _cloudx_sdk_match_network(network) if _is_cloudx_sdk_network(network) else "",
    }

def _register_sdk_expected(network, adapter="", sdk="", log_search="", source="", match_network=""):
    expected_key = _normalize_sdk_network_name(network)
    if not expected_key:
        return ""
    existing = sdk_check_expected_map.setdefault(expected_key, {
        "display_name": network,
        "adapter": "",
        "sdk": "",
        "log_search": "",
        "source": "",
        "match_network": "",
    })
    existing["display_name"] = existing.get("display_name") or network
    if adapter:
        existing["adapter"] = adapter
    if sdk:
        existing["sdk"] = sdk
    if log_search:
        existing["log_search"] = log_search
    if source:
        existing["source"] = source
    if match_network:
        existing["match_network"] = match_network
    if expected_key not in sdk_check_expected_order:
        sdk_check_expected_order.append(expected_key)
    return expected_key


def _sdk_state_network_keys(device_id):
    keys = []
    seen = set()
    device_state = sdk_check_runtime_state.get(device_id, {})
    for expected_key in sdk_check_expected_order:
        if expected_key not in seen:
            keys.append(expected_key)
            seen.add(expected_key)
    for network_key in device_state.keys():
        if network_key not in seen:
            keys.append(network_key)
            seen.add(network_key)
    return keys


def _ensure_sdk_expected_blocks_for_device(device_id):
    device_state = sdk_check_runtime_state.setdefault(device_id, {})
    for expected_key in sdk_check_expected_order:
        expected = sdk_check_expected_map.get(expected_key, {})
        if expected_key not in device_state:
            device_state[expected_key] = {
                "display_name": expected.get("display_name", expected_key),
                "sdk_version": "",
                "adapter_version": "",
                "native_version": "",
                "observed_network_name": "",
                "adapter_missing": False,
                "verification": "",
                "expected_key": expected_key,
                "updated_at": time.time(),
            }


def _extract_json_field_version(line, field_name):
    pattern = re.compile(rf'"{re.escape(field_name)}"\s*:\s*"([^"]+)"', re.IGNORECASE)
    match = pattern.search(line)
    return match.group(1).strip() if match else ""


def _sdk_crashlytics_game_version(device_id):
    """Crashlytics version of the game: the Package Log target, else the app in
    the foreground, else the app whose process printed ad-network lines.
    Other apps' versions are never shown, even other known games started in
    the background (e.g. by a push) before the game under test runs."""
    seen = sdk_crashlytics_versions_by_package.get(device_id) or {}
    pid_packages = sdk_android_pid_package.get(device_id) or {}
    candidates = [target_package_name, (installation_id_state.get(device_id) or {}).get("package_id", "")]
    candidates += [pid_packages.get(pid, "") for pid in reversed(sdk_android_game_pids.get(device_id) or [])]
    for package in candidates:
        package = (package or "").strip()
        if package and package not in SDK_CRASHLYTICS_IGNORED_PACKAGES and package in seen:
            return seen[package]
    return ""


def _android_log_pid(line):
    match = ANDROID_LOGCAT_PID_PATTERN.match(str(line or ""))
    return match.group(1) if match else ""


def _sdk_android_mark_game_pid(line, device_id):
    """An ad-network SDK line came from this PID: it is the game. Show the
    Crashlytics version its package already printed (it comes before the ads)."""
    pid = _android_log_pid(line)
    pids = sdk_android_game_pids.setdefault(device_id, [])
    if not pid or pid in pids:
        return False
    pids.append(pid)
    version = _sdk_crashlytics_game_version(device_id)
    if not version:
        return False
    block = _sdk_check_block_for_device(device_id, "Firebase Crashlytics")
    if block.get("sdk_version") == version:
        return False
    block["sdk_version"] = version
    return True


def _refresh_sdk_crashlytics_for_device(device_id):
    """Foreground app changed: show the Crashlytics version logged by that game."""
    with lock:
        if not sdk_check_active or not sdk_crashlytics_versions_by_package.get(device_id):
            return False
        version = _sdk_crashlytics_game_version(device_id)
        if not version:
            return False
        block = _sdk_check_block_for_device(device_id, "Firebase Crashlytics")
        if block.get("sdk_version") == version:
            return False
        block["sdk_version"] = version
    _emit_sdk_check_results()
    return True


def _ios_log_process_name(line):
    """Process name of an iOS syslog line ("TrainIdle" in "Nov 17 14:42:42 iPhone TrainIdle(UnityFramework)[2281] ...")."""
    match = IOS_SYSLOG_PROCESS_PATTERN.match(str(line or ""))
    return match.group(1) if match else ""


def _sdk_ios_is_game_process(device_id, process):
    target = (target_package_name or "").strip().lower()
    return bool(process) and (process.lower() == target or sdk_ios_game_process.get(device_id) == process)


def _sdk_ios_mark_game_process(line, device_id):
    """An ad-network SDK line came from this process: it is the game. Show the
    Firebase versions that process already printed (they come before the ads)."""
    process = _ios_log_process_name(line)
    if not process or sdk_ios_game_process.get(device_id) == process:
        return False
    sdk_ios_game_process[device_id] = process
    changed = False
    for network_name, version in (sdk_ios_firebase_by_process.get(device_id, {}).get(process) or {}).items():
        block = _sdk_check_block_for_device(device_id, network_name)
        if block.get("sdk_version") != version:
            block["sdk_version"] = version
            changed = True
    return changed


def _process_sdk_external_line(line, device_id):
    normalized_line = _normalize_sdk_search_text(line)
    compact_line = _normalize_sdk_search_compact(line)
    platform = active_platform
    changed = False

    def update_block(network_name, sdk_version=None, adapter_version=None, adapter_missing=False):
        nonlocal changed
        block = _sdk_check_block_for_device(device_id, network_name)
        if sdk_version is not None and block.get("sdk_version") != sdk_version:
            block["sdk_version"] = sdk_version
            changed = True
        if adapter_version is not None and (block.get("adapter_version") != adapter_version or block.get("adapter_missing")):
            block["adapter_version"] = adapter_version
            block["adapter_missing"] = False
            changed = True
        if adapter_missing and (not block.get("adapter_missing") or block.get("adapter_version")):
            block["adapter_missing"] = True
            block["adapter_version"] = ""
            changed = True

    def update_ios_firebase(network_name, version):
        """iOS: keep the version per process; show it only for the game's process."""
        process = _ios_log_process_name(line)
        if not process:
            update_block(network_name, sdk_version=version)
            return
        sdk_ios_firebase_by_process.setdefault(device_id, {}).setdefault(process, {})[network_name] = version
        if _sdk_ios_is_game_process(device_id, process):
            update_block(network_name, sdk_version=version)

    def update_single_expected_version(network_name, version):
        """Put a one-version log into the version column used by its preset row."""
        expected_key = _match_sdk_expected_key(network_name) or _normalize_sdk_network_name(network_name)
        expected = sdk_check_expected_map.get(expected_key, {})
        if expected.get("sdk") and not expected.get("adapter"):
            update_block(network_name, sdk_version=version)
        else:
            update_block(network_name, adapter_version=version)

    if platform == "ios":
        for item in sdk_check_search_list:
            pattern_norm = item.get("search_pattern_normalized", "")
            pattern_compact = item.get("search_pattern_compact", "")
            if pattern_norm and (pattern_norm in normalized_line or (pattern_compact and pattern_compact in compact_line)):
                version = item.get("version", "")
                field = item.get("field", "adapter")
                network_name = item.get("display_name") or item.get("network") or item.get("version_label") or item.get("search_pattern")
                expected_key = _match_sdk_expected_key(network_name) or _normalize_sdk_network_name(network_name)
                if expected_key == "firebasecrashlytics":
                    continue
                if field == "sdk":
                    update_block(network_name, sdk_version=version)
                elif field == "both":
                    update_block(network_name, sdk_version=version, adapter_version=version)
                else:
                    update_block(network_name, adapter_version=version)

    if "advertysdk" in normalized_line:
        match = re.search(r'AdvertySDK\s+([0-9]+(?:\.[0-9]+)+)', line, re.IGNORECASE)
        if match:
            update_block("Adverty", adapter_version=match.group(1))
    if "gadsmeservice->initialize" in normalized_line:
        version = _extract_json_field_version(line, "Version")
        if version:
            update_block("Gadsme", adapter_version=version)
    if "gadsme sdk version" in normalized_line:
        match = re.search(r'Gadsme\s+sdk\s+version\s*:\s*([0-9]+(?:\.[0-9]+)+)', line, re.IGNORECASE)
        if match:
            update_block("Gadsme", adapter_version=match.group(1))
    if "audiomob" in normalized_line:
        match = AUDIOMOB_OPEN_MEASUREMENT_SDK_PATTERN.search(line)
        if not match:
            match = re.search(r'Audiomob\s+v?([0-9]+(?:\.[0-9]+)+)', line, re.IGNORECASE)
        if match:
            version = match.groupdict().get("version") or match.group(1)
            update_single_expected_version("AudioMob", version)
    if "adquality" in normalized_line:
        match = re.search(r'AdQuality\s+([0-9]+(?:\.[0-9]+)+)', line, re.IGNORECASE)
        if match:
            version = match.group(1)
            update_block("AdQuality", adapter_version=version, sdk_version=version)
    if "facebook unity sdk" in normalized_line:
        match = re.search(r'Facebook\s+Unity\s+SDK\s+v?([0-9]+(?:\.[0-9]+)+)', line, re.IGNORECASE)
        if match:
            update_block("Facebook SDK", adapter_version=match.group(1))
    if "fbandroidsdk/" in normalized_line:
        match = re.search(r'FBAndroidSDK/([0-9]+(?:\.[0-9]+)+)', line, re.IGNORECASE)
        if match:
            update_block("Facebook SDK", sdk_version=match.group(1))
    if platform == "ios" and "fbiossdk/" in normalized_line:
        match = re.search(r'FBiOSSDK/([0-9]+(?:\.[0-9]+)+)', line, re.IGNORECASE)
        if match:
            update_block("Facebook SDK", sdk_version=match.group(1))
    if "appmetrica" in normalized_line and "release type" in normalized_line and "version" in normalized_line:
        match = re.search(r'AppMetrica.*?Version\s+([0-9]+(?:\.[0-9]+)+)', line, re.IGNORECASE)
        if match:
            update_block("AppMetrica", sdk_version=match.group(1))
    if "appsflyer" in normalized_line or "android_unity" in normalized_line:
        adapter_match = re.search(r'"pluginVersion"\s*:\s*"([0-9]+(?:\.[0-9]+)+)"', line, re.IGNORECASE)
        if not adapter_match and "android_unity" in normalized_line:
            adapter_match = re.search(r'"platform"\s*:\s*"android_unity"[^{}]*?"version"\s*:\s*"([0-9]+(?:\.[0-9]+)+)"', line, re.IGNORECASE)
        if adapter_match:
            update_block("Appsflyer", adapter_version=adapter_match.group(1))
        appsflyer_sdk = ""
        sdk_json_match = re.search(r'"AppsFlyer\.getSdkVersion\(\)"\s*:\s*"version\s*:\s*([0-9]+(?:\.[0-9]+)+)', line, re.IGNORECASE)
        if sdk_json_match:
            appsflyer_sdk = sdk_json_match.group(1)
        if not appsflyer_sdk:
            sdk_field = _extract_json_field_version(line, "AppsFlyer.getSdkVersion()")
            if sdk_field:
                sdk_match = re.search(r'version\s*:\s*([0-9]+(?:\.[0-9]+)+)', sdk_field, re.IGNORECASE)
                if sdk_match:
                    appsflyer_sdk = sdk_match.group(1)
        if not appsflyer_sdk and "appsflyer:" in normalized_line:
            match = re.search(r'AppsFlyer:\s*\(v?([0-9]+(?:\.[0-9]+)+)', line, re.IGNORECASE)
            if match:
                appsflyer_sdk = match.group(1)
        if appsflyer_sdk:
            update_block("Appsflyer", sdk_version=appsflyer_sdk)
    if "clientsdk:" in normalized_line and "unity" in normalized_line:
        if platform == "ios":
            match = re.search(r'unity\s*([0-9]+(?:\.[0-9]+)+)\s*@\s*ios\s*([0-9]+(?:\.[0-9]+)+)', line, re.IGNORECASE)
        else:
            match = re.search(r'unity\s*([0-9]+(?:\.[0-9]+)+)\s*@\s*(?:android|adroid)\s*([0-9]+(?:\.[0-9]+)+)', line, re.IGNORECASE)
        if match:
            update_block("Adjust", adapter_version=match.group(1), sdk_version=match.group(2))
    if platform == "ios":
        firebase_analytics_version = _extract_first_sdk_version(line, [
            r'Analytics\s+v\.?([0-9]+(?:\.[0-9]+)+)\s+started',
            r'FirebaseAnalytics[^0-9]*([0-9]+(?:\.[0-9]+)+)',
        ])
        if firebase_analytics_version:
            update_ios_firebase("Firebase Analytics", firebase_analytics_version)
        firebase_messaging_version = _extract_first_sdk_version(line, [
            r'([0-9]+(?:\.[0-9]+)+)\s*-\s*\[FirebaseMessaging\]',
            r'FirebaseMessaging[^0-9]*([0-9]+(?:\.[0-9]+)+)',
        ])
        if firebase_messaging_version:
            update_ios_firebase("Firebase Cloud Messaging", firebase_messaging_version)
    firebase_crashlytics_version = ""
    if platform == "ios":
        firebase_crashlytics_version = _extract_first_sdk_version(line, [
            r'\[Firebase/Crashlytics\]\s*Version\s*([0-9]+(?:\.[0-9]+)+)',
        ])
        if firebase_crashlytics_version and "[firebase/crashlytics]" in normalized_line:
            update_ios_firebase("Firebase Crashlytics", firebase_crashlytics_version)
    else:
        firebase_crashlytics_match = re.search(
            r'Initializing Firebase Crashlytics\s+([0-9]+(?:\.[0-9]+)+)(?:\s+for\s+([A-Za-z0-9_.]+))?',
            line,
            re.IGNORECASE,
        )
        if firebase_crashlytics_match and "initializing firebase crashlytics" in normalized_line:
            crashlytics_package = (firebase_crashlytics_match.group(2) or "").strip()
            if not crashlytics_package:
                update_block("Firebase Crashlytics", sdk_version=firebase_crashlytics_match.group(1))
            else:
                # logcat holds every app on the phone: keep the version per
                # app and show the game's own (see _sdk_crashlytics_game_version).
                sdk_crashlytics_versions_by_package.setdefault(device_id, {})[crashlytics_package] = (
                    firebase_crashlytics_match.group(1)
                )
                crashlytics_pid = _android_log_pid(line)
                if crashlytics_pid:
                    sdk_android_pid_package.setdefault(device_id, {})[crashlytics_pid] = crashlytics_package
                game_version = _sdk_crashlytics_game_version(device_id)
                if game_version:
                    update_block("Firebase Crashlytics", sdk_version=game_version)
    if platform == "ios":
        firebase_performance_version = _extract_first_sdk_version(line, [
            r'([0-9]+(?:\.[0-9]+)+)\s*-\s*\[FirebasePerformance\]',
            r'FirebasePerformance[^0-9]*([0-9]+(?:\.[0-9]+)+)',
        ])
        if firebase_performance_version:
            update_ios_firebase("Firebase Performance Monitoring", firebase_performance_version)

    return changed


def _update_sdk_max_block(device_id, expected_key, sdk_version=None, adapter_version=None, observed_network_name=""):
    expected = sdk_check_expected_map.get(expected_key, {})
    if not expected:
        return False
    display_name = expected.get("display_name") or expected_key
    block = _sdk_check_block_for_device(device_id, display_name)
    changed = False
    if sdk_version is not None and block.get("sdk_version") != sdk_version:
        block["sdk_version"] = sdk_version
        changed = True
    if adapter_version is not None and (
        block.get("adapter_version") != adapter_version or block.get("adapter_missing")
    ):
        block["adapter_version"] = adapter_version
        block["adapter_missing"] = False
        changed = True
    if observed_network_name and block.get("observed_network_name") != observed_network_name:
        block["observed_network_name"] = observed_network_name
        changed = True
    block["expected_key"] = expected_key
    block["display_name"] = display_name
    block["updated_at"] = time.time()
    return changed


def _process_sdk_max_line(line, device_id):
    """Parse MAX core version logs and MAX adapter health telemetry."""
    if active_platform not in {"android", "ios"}:
        return False
    raw_line = str(line or "")
    changed = False

    core_matches = (
        SDK_MAX_CORE_INITIALIZATION_PATTERN.search(raw_line),
        SDK_MAX_CORE_VERSION_PATTERN.search(raw_line),
    )
    for core_match in core_matches:
        if not core_match:
            continue
        expected_key = _match_max_sdk_expected_key("MAX / AppLovin - MAX")
        if expected_key:
            changed = _update_sdk_max_block(
                device_id,
                expected_key,
                sdk_version=core_match.group("version"),
            ) or changed

    if SDK_MAX_HEALTH_EVENTS_PATTERN.search(raw_line):
        adapter_match = SDK_MAX_ADAPTER_VERSION_FIELD_PATTERN.search(raw_line)
        network_match = SDK_MAX_NETWORK_NAME_FIELD_PATTERN.search(raw_line)
        if adapter_match and network_match:
            observed_network_name = network_match.group("network").strip().strip("'\"")
            expected_key = _match_max_sdk_expected_key(observed_network_name)
            if expected_key:
                changed = _update_sdk_max_block(
                    device_id,
                    expected_key,
                    adapter_version=adapter_match.group("version"),
                    observed_network_name=observed_network_name,
                ) or changed

    return changed


def _process_sdk_max_stream_line(line, device_id):
    """Parse MAX SDK telemetry without changing the shared iOS log reader."""
    raw_line = str(line or "")
    if active_platform != "ios":
        return _process_sdk_max_line(raw_line, device_id)

    pending = sdk_max_ios_pending_lines.get(device_id, "")
    if pending:
        if SDK_MAX_IOS_RECORD_START_PATTERN.match(raw_line):
            sdk_max_ios_pending_lines.pop(device_id, None)
            changed = _process_sdk_max_line(pending, device_id)
            return _process_sdk_max_stream_line(raw_line, device_id) or changed

        combined = f"{pending}\n{raw_line}"
        if "}" in raw_line:
            sdk_max_ios_pending_lines.pop(device_id, None)
            return _process_sdk_max_line(combined, device_id)
        sdk_max_ios_pending_lines[device_id] = combined
        return False

    core_pending = sdk_max_ios_core_pending_lines.get(device_id, "")
    if core_pending:
        if SDK_MAX_IOS_RECORD_START_PATTERN.match(raw_line):
            sdk_max_ios_core_pending_lines.pop(device_id, None)
            changed = _process_sdk_max_line(core_pending, device_id)
            return _process_sdk_max_stream_line(raw_line, device_id) or changed

        combined = f"{core_pending}\n{raw_line}"
        if SDK_MAX_CORE_VERSION_PATTERN.search(combined):
            sdk_max_ios_core_pending_lines.pop(device_id, None)
            return _process_sdk_max_line(combined, device_id)
        sdk_max_ios_core_pending_lines[device_id] = combined
        return False

    if (
        SDK_MAX_HEALTH_EVENTS_PATTERN.search(raw_line)
        and "{" in raw_line
        and "}" not in raw_line
    ):
        sdk_max_ios_pending_lines[device_id] = raw_line
        return False

    if SDK_MAX_IOS_CORE_MARKER_PATTERN.search(raw_line):
        if SDK_MAX_CORE_VERSION_PATTERN.search(raw_line):
            return _process_sdk_max_line(raw_line, device_id)
        sdk_max_ios_core_pending_lines[device_id] = raw_line
        return False

    return _process_sdk_max_line(raw_line, device_id)


# --- HELPER FUNCTIONS FOR FORMATTING ---
def format_json_html(data):
    """Format JSON object to HTML string with indentation and colors"""
    try:
        if isinstance(data, str):
            # Try to parse string as JSON if possible
            if data.strip().startswith('{') or data.strip().startswith('['):
                try:
                    data = json.loads(data)
                except: pass
        
        # If it's a dict or list, dump it pretty
        if isinstance(data, (dict, list)):
            # ensure_ascii=False để hiển thị tiếng Việt đúng
            json_str = json.dumps(data, indent=2, ensure_ascii=False)
            return f'<pre class="text-xs bg-gray-50 p-2 rounded border border-gray-200 overflow-x-auto font-mono text-gray-700">{html.escape(json_str)}</pre>'
        return str(data)
    except:
        return str(data)


def format_adjust_config_html(data):
    try:
        if isinstance(data, str):
            data = json.loads(data)
        if not isinstance(data, dict):
            return format_json_html(data)

        special_keys = {
            "IsSendingInBackgroundEnabled",
            "IsCostDataInAttributionEnabled",
            "IsAdServicesEnabled",
            "IsIdfaReadingEnabled",
        }

        def render_value(value):
            if isinstance(value, dict):
                return render_dict(value, 0)
            if isinstance(value, list):
                return html.escape(json.dumps(value, ensure_ascii=False))
            if isinstance(value, str):
                return f'"{html.escape(value)}"'
            return html.escape(json.dumps(value, ensure_ascii=False))

        def render_dict(obj, indent_level):
            indent = "&nbsp;" * (indent_level * 4)
            inner_indent = "&nbsp;" * ((indent_level + 1) * 4)
            lines = [f"{indent}{{"]
            entries = list(obj.items())
            for idx, (key, value) in enumerate(entries):
                comma = "," if idx < len(entries) - 1 else ""
                line_class = ""
                if key in special_keys:
                    line_class = "text-green-600 font-semibold" if value is True else "text-red-600 font-semibold"

                if isinstance(value, dict):
                    value_html = render_dict(value, indent_level + 1)
                    lines.append(
                        f'{inner_indent}<span class="{line_class}">"{html.escape(str(key))}": {value_html}{comma}</span>'
                    )
                else:
                    lines.append(
                        f'{inner_indent}<span class="{line_class}">"{html.escape(str(key))}": {render_value(value)}{comma}</span>'
                    )
            lines.append(f"{indent}}}")
            return "<br>".join(lines)

        rendered = render_dict(data, 0)
        return f'<pre class="text-xs bg-gray-50 p-2 rounded border border-gray-200 overflow-x-auto font-mono text-gray-700">{rendered}</pre>'
    except Exception:
        return format_json_html(data)


def format_param_issue_html(title, items, color_class, chunk_size=4):
    if not items:
        return ""
    ordered = [html.escape(str(x)) for x in sorted(items)]
    lines = "<br>".join(f"&nbsp;&nbsp;{item}" for item in ordered)
    return (
        f'<div class="{color_class} text-xs mb-2 break-words leading-5">'
        f'<div>{html.escape(title)}:</div>'
        f'<div class="font-normal">{lines}</div>'
        f'</div>'
    )

def extract_json_object_from_text(text):
    """Extract first JSON object substring from text by brace matching."""
    try:
        start_idx = text.find('{')
        if start_idx == -1:
            return None
        open_braces = 0
        for i in range(start_idx, len(text)):
            if text[i] == '{':
                open_braces += 1
            elif text[i] == '}':
                open_braces -= 1
                if open_braces == 0:
                    return text[start_idx:i+1]
        return None
    except:
        return None


def _parse_price_rotation_log(log_entry, device_id):
    """Parse exact RewardedBidding/InterstitialBidding and Rewarded/Interstitial/Banner/MREC markers."""
    raw_log = str(log_entry or "").strip()
    if not raw_log:
        return None

    # Games write the marker in mixed case ("[Ad,Mrec", "[Ad,MREC"), so match it case-insensitively.
    # ASCII-only lowering keeps every index aligned with raw_log.
    search_log = raw_log.translate(_ASCII_LOWER)
    marker_candidates = []
    for bidding_name, marker_prefix in PRICE_ROTATION_PREFIXES:
        marker_start = search_log.find(marker_prefix.lower())
        if marker_start == -1:
            continue
        type_start = marker_start + len(marker_prefix)
        if type_start < len(raw_log) and raw_log[type_start] in ",]":
            marker_candidates.append((marker_start, bidding_name, marker_prefix))

    if not marker_candidates:
        return None

    marker_start, bidding_name, marker_prefix = min(marker_candidates, key=lambda item: item[0])
    type_start = marker_start + len(marker_prefix)
    marker_end = raw_log.find("]", type_start)
    if marker_end == -1:
        return None

    rotation_type = raw_log[type_start:marker_end].strip().lstrip(",").strip()
    if not rotation_type:
        service_text = raw_log[marker_end + 1:].lstrip()
        cap_service = f"{bidding_name}CapService"
        rotation_type = f"{bidding_name}Cap" if service_text.lower().startswith(cap_service.lower()) else marker_prefix[len("[Ad,"):]
    payload_text = raw_log[marker_end + 1:].strip()
    json_text = extract_json_object_from_text(payload_text)
    parsed_json = None
    details = payload_text or "No JSON payload"

    if json_text:
        try:
            parsed_json = json.loads(json_text)
            details = json.dumps(parsed_json, ensure_ascii=False, indent=2)
        except (TypeError, ValueError):
            details = json_text

    return {
        "device_id": device_id,
        "device_name": get_device_name(device_id),
        "bidding_name": bidding_name,
        "type": rotation_type,
        "details": details,
        "raw_log": raw_log,
        "json_data": json.dumps(parsed_json, ensure_ascii=False) if parsed_json is not None else "{}",
    }


def process_price_rotation_log(log_entry, device_id):
    if is_paused:
        return

    parsed = _parse_price_rotation_log(log_entry, device_id)
    if not parsed:
        return
    if _normalize_price_rotation_type(parsed.get("type")) in PRICE_ROTATION_HIDDEN_TYPES:
        return

    with lock:
        repeat = _accept_exact_record(
            "price_rotation",
            device_id,
            parsed.get("raw_log", ""),
            parsed.get("bidding_name", ""),
            parsed.get("type", ""),
        )
        if not repeat:
            return
        if repeat > 1:
            parsed["repeat"] = repeat
        _live_table_append("price_rotation", parsed)
        snapshot = True

def _decode_ios_levelplay_json_text(text):
    # iOS syslog sometimes writes \" as \134", which is not valid JSON.
    return (text or "").replace(r"\134", "\\")

def _parse_callback_json_payload(json_str):
    for candidate in (json_str, _decode_ios_levelplay_json_text(json_str)):
        try:
            data = json.loads(candidate)
            break
        except Exception:
            data = None
    if not isinstance(data, dict):
        return None

    for key in ("adInfo", "error", "impressionData", "LevelPlayImpressionData"):
        value = data.get(key)
        if isinstance(value, str):
            nested_text = _decode_ios_levelplay_json_text(value).strip()
            if nested_text.startswith("{") and nested_text.endswith("}"):
                try:
                    data[key] = json.loads(nested_text)
                except Exception:
                    pass
    return data

def _expand_json_string_values(value, depth=0):
    """Parse string values that hold JSON (e.g. Adverty "placement") so they show as a tree."""
    if depth > 8:
        return value
    if isinstance(value, str):
        text = value.strip()
        if (text.startswith("{") and text.endswith("}")) or (text.startswith("[") and text.endswith("]")):
            try:
                return _expand_json_string_values(json.loads(text), depth + 1)
            except ValueError:
                pass
        return value
    if isinstance(value, list):
        return [_expand_json_string_values(item, depth + 1) for item in value]
    if isinstance(value, dict):
        return {key: _expand_json_string_values(item, depth + 1) for key, item in value.items()}
    return value

def _find_first_key_deep(data, keys):
    if isinstance(data, dict):
        for key, value in data.items():
            if key in keys:
                return value
            found = _find_first_key_deep(value, keys)
            if found is not None:
                return found
    elif isinstance(data, list):
        for value in data:
            found = _find_first_key_deep(value, keys)
            if found is not None:
                return found
    return None

def _normalize_ad_format_label(value, fallback=""):
    raw = str(value or fallback or "").strip().lower()
    if raw == "mrec":
        return "MREC"
    if raw == "banner":
        return "Banner"
    if raw in {"reward", "rewarded", "rewarded_video", "rewardedvideo"}:
        return "Reward"
    if raw in {"interstitial", "inter"}:
        return "Interstitial"
    return str(value or fallback or "").strip()

def _levelplay_impression_event_name(data, fallback_format=""):
    ad_format = _find_first_key_deep(data, {"AdFormat", "adFormat", "ad_format"})
    label = _normalize_ad_format_label(ad_format, fallback_format)
    return f"_OnLevelPlayImpressionDataReadyEvent - {label}" if label else "_OnLevelPlayImpressionDataReadyEvent"


def _normalize_levelplay_ad_unit_label(value):
    raw = str(value or "").strip()
    normalized = raw.lower().replace("_", "").replace("-", "")
    if "banner" in normalized:
        return "Banner"
    if "reward" in normalized:
        return "Rewarded"
    if "interstitial" in normalized or normalized == "inter":
        return "Interstitial"
    return raw


def _levelplay_impression_data_event_name(data):
    ad_unit_name = ""
    for key in ("mediationAdUnitName", "adUnitName", "adUnit", "adFormat"):
        value = _find_first_key_deep(data, {key})
        if str(value or "").strip():
            ad_unit_name = _normalize_levelplay_ad_unit_label(value)
            break
    return f"LevelPlayImpressionData - {ad_unit_name}" if ad_unit_name else "LevelPlayImpressionData"


def _record_named_provider_callback(log_entry, device_id, event_name, callback_type, ad_unit_label=""):
    after_keyword = str(log_entry or "").split(event_name, 1)[1].strip()
    json_str = extract_json_object_from_text(after_keyword)
    details = "Callback fired"
    json_data_for_log = "{}"
    if json_str:
        data = _parse_callback_json_payload(json_str)
        if data is not None:
            details = format_json_html(data)
            json_data_for_log = json.dumps(data, ensure_ascii=False)
        else:
            details = (
                '<div class="text-xs font-mono break-all text-red-600">JSON Parse Error</div>'
                f'<div class="text-xs font-mono break-all">{html.escape(json_str)}</div>'
            )
    elif after_keyword:
        details = f'<div class="text-xs font-mono break-all">{html.escape(after_keyword.lstrip(":").strip())}</div>'

    display_name = f"{event_name} - {ad_unit_label}" if ad_unit_label else event_name
    _append_callback_ad_row({
        "device_id": device_id,
        "device_name": get_device_name(device_id),
        "type": callback_type,
        "event_name": display_name,
        "details": details,
        "raw_log": str(log_entry or "").strip(),
        "json_data": json_data_for_log,
    })

def split_top_level_csv(text):
    parts = []
    current = []
    depth = 0
    in_single = False
    in_double = False
    escape = False
    for ch in text:
        current.append(ch)
        if escape:
            escape = False
            continue
        if ch == '\\':
            escape = True
            continue
        if ch == "'" and not in_double:
            in_single = not in_single
            continue
        if ch == '"' and not in_single:
            in_double = not in_double
            continue
        if in_single or in_double:
            continue
        if ch in '{[(':
            depth += 1
        elif ch in '}])':
            depth = max(0, depth - 1)
        elif ch == ',' and depth == 0:
            current.pop()
            part = ''.join(current).strip()
            if part:
                parts.append(part)
            current = []
    tail = ''.join(current).strip()
    if tail:
        parts.append(tail)
    return parts


def parse_levelplay_impression_text(payload):
    payload = (payload or '').strip()
    marker = 'LevelPlayImpressionData'
    if payload.startswith(marker):
        payload = payload[len(marker):].strip()
    if not (payload.startswith('{') and payload.endswith('}')):
        return None
    inner = payload[1:-1].strip()
    result = {}
    for item in split_top_level_csv(inner):
        if '=' not in item:
            continue
        key, raw = item.split('=', 1)
        key = key.strip()
        raw = raw.strip()
        if raw.startswith("'") and raw.endswith("'"):
            value = raw[1:-1]
        elif raw in ('null', 'None'):
            value = None
        elif raw == '':
            value = ''
        else:
            try:
                if any(ch in raw for ch in '.eE'):
                    value = float(raw)
                else:
                    value = int(raw)
            except:
                value = raw
        result[key] = value
    return result or None


def parse_appmetrica_adrevenue_text(payload):
    payload = (payload or "").strip()
    marker = "AdRevenue{"
    if payload.startswith(marker) and payload.endswith("}"):
        payload = payload[len(marker):-1].strip()

    result = {}
    for item in split_top_level_csv(payload):
        if "=" not in item:
            continue
        key, raw = item.split("=", 1)
        key = key.strip()
        raw = raw.strip()

        if key == "payload" and raw.startswith("{") and raw.endswith("}"):
            try:
                result[key] = json.loads(raw)
            except:
                result[key] = raw
            continue

        if raw.startswith("'") and raw.endswith("'"):
            value = raw[1:-1]
        elif raw in ("null", "None", "<null>"):
            value = None
        elif raw == "":
            value = ""
        elif raw.lower() == "true":
            value = True
        elif raw.lower() == "false":
            value = False
        else:
            try:
                if any(ch in raw for ch in ".eE"):
                    value = float(raw)
                else:
                    value = int(raw)
            except:
                value = raw
        result[key] = value
    return result or None

def _read_profile_sheet(ws, allow_default_fill=True):
    event_map = {}
    current_event = None
    header_row = 1
    game_name = ""

    if str(ws.cell(1, 2).value or "").strip().lower() == "game":
        game_name = str(ws.cell(1, 3).value or "").strip()
        header_row = 2

    for r in range(header_row + 1, ws.max_row + 1):
        event_val = ws.cell(r, 2).value
        param_cell = ws.cell(r, 3)
        param_val = param_cell.value

        if event_val:
            current_event = str(event_val).strip()
            if current_event:
                event_map.setdefault(current_event, {"specific": [], "default": []})

        if current_event and param_val:
            param = str(param_val).strip()
            fill = param_cell.fill
            fg = fill.fgColor.rgb if fill and fill.fgColor else None
            is_default = allow_default_fill and (fg == DEFAULT_PARAM_FILL)
            bucket = "default" if is_default else "specific"
            event_map[current_event][bucket].append(param)

    seen = set()
    merged_default = []
    for data in event_map.values():
        for p in data["default"]:
            if p not in seen:
                seen.add(p)
                merged_default.append(p)
    return game_name, merged_default, {k: v["specific"] for k, v in event_map.items()}


def _normalize_default_ad_event_token(value):
    return re.sub(r"[^a-z0-9]+", "", str(value or "").strip().casefold())


def _normalize_default_ad_event_provider(value):
    aliases = {
        "ironsource": "ironsource",
        "iron": "ironsource",
        "max": "max",
        "applovin": "max",
        "applovinmax": "max",
        "cloudx": "cloudx",
        "ascendx": "ascendx",
    }
    return aliases.get(_normalize_default_ad_event_token(value), "")


def _normalize_default_ad_event_simple_category(value):
    aliases = {
        "audioads": "audioads",
        "audioad": "audioads",
        "inplayads": "inplayads",
        "inplayad": "inplayads",
        "inplay": "inplayads",
    }
    return aliases.get(_normalize_default_ad_event_token(value), "")


def _normalize_default_ad_event_simple_provider(value):
    aliases = {
        "odeeo": "odeeo",
        "audiomob": "audiomob",
        "adverty": "adverty",
        "gadsme": "gadsme",
    }
    return aliases.get(_normalize_default_ad_event_token(value), "")


def _normalize_default_ad_event_format(value):
    aliases = {
        "interstitial": "interstitial",
        "rewarded": "rewarded",
        "rewardedvideo": "rewarded",
        "banner": "banner",
        # Some games report their banner placement as "leader" (leaderboard
        # size); it counts as Banner too.
        "leader": "banner",
        "mrec": "mrec",
        "mediumrectangle": "mrec",
    }
    return aliases.get(_normalize_default_ad_event_token(value), "")


def _normalize_default_ad_event_param_key(value):
    token = _normalize_default_ad_event_token(value)
    return {
        "adplatform": "ad_platform",
        "adformat": "ad_format",
    }.get(token, "")


def _normalize_default_ad_event_name(value):
    return str(value or "").strip().casefold()


def _is_default_ad_event_name(value):
    text = str(value or "").strip()
    if not text.casefold().startswith("ad_"):
        return False
    return _normalize_default_ad_event_param_key(text) == ""


def _new_default_ad_event_config():
    return {
        ad_format: {provider: [] for provider in DEFAULT_AD_EVENT_PROVIDERS}
        for ad_format in DEFAULT_AD_EVENT_FORMATS
    }


def _new_default_ad_event_simple_config():
    return {
        category: {provider: [] for provider in DEFAULT_AD_EVENT_SIMPLE_PROVIDERS[category]}
        for category in DEFAULT_AD_EVENT_SIMPLE_CATEGORIES
    }


def _read_default_ad_event_sheet(ws, provider):
    """Read one provider sheet laid out as horizontal or vertical format blocks."""
    records = {}

    # The reference template has four merged headings on one row. The first
    # occurrence of each format is the heading; later occurrences are values
    # in the ad_format parameter rows and must not become new blocks.
    headings_by_format = {}
    for row in ws.iter_rows():
        for cell in row:
            ad_format = _normalize_default_ad_event_format(cell.value)
            if ad_format and ad_format not in headings_by_format:
                headings_by_format[ad_format] = (cell.row, cell.column)

    headings = sorted(
        (
            ad_format,
            position[0],
            position[1],
        )
        for ad_format, position in headings_by_format.items()
    )

    for ad_format, heading_row, heading_column in headings:
        # A following heading in the same column means vertically stacked
        # blocks. A following heading in the same row means side-by-side
        # blocks. This keeps the parser compatible with both spreadsheet forms.
        vertical_boundaries = [
            row
            for _, row, column in headings
            if column == heading_column and row > heading_row
        ]
        horizontal_boundaries = [
            column
            for _, row, column in headings
            if row == heading_row and column > heading_column
        ]
        row_end = min(vertical_boundaries) - 1 if vertical_boundaries else ws.max_row
        column_end = min(horizontal_boundaries) - 1 if horizontal_boundaries else ws.max_column
        current_event = None

        for row in range(heading_row + 1, row_end + 1):
            event_value = ws.cell(row, heading_column).value
            if _is_default_ad_event_name(event_value):
                current_event = str(event_value).strip()
                records.setdefault((ad_format, current_event), {})

            if not current_event:
                continue

            record = records.setdefault((ad_format, current_event), {})
            for column in range(heading_column + 1, column_end + 1):
                key = _normalize_default_ad_event_param_key(ws.cell(row, column).value)
                if not key:
                    continue
                value = None
                for value_column in range(column + 1, column_end + 1):
                    value_cell = ws.cell(row, value_column)
                    if value_cell.value is not None and str(value_cell.value).strip():
                        value = str(value_cell.value).strip()
                        break
                if value:
                    record[key] = value

    parsed = {ad_format: [] for ad_format in DEFAULT_AD_EVENT_FORMATS}
    for (ad_format, event_name), params in records.items():
        configured_provider = _normalize_default_ad_event_provider(params.get("ad_platform"))
        configured_format = _normalize_default_ad_event_format(params.get("ad_format"))
        if configured_provider != provider or configured_format != ad_format:
            continue
        if event_name not in parsed[ad_format]:
            parsed[ad_format].append(event_name)
    return parsed


def _read_default_ad_event_config(wb):
    config = _new_default_ad_event_config()
    for ws in wb.worksheets:
        provider = _normalize_default_ad_event_provider(ws.title)
        if provider not in DEFAULT_AD_EVENT_PROVIDERS:
            continue
        parsed = _read_default_ad_event_sheet(ws, provider)
        for ad_format, event_names in parsed.items():
            config[ad_format][provider].extend(event_names)
    return config


def _read_default_ad_event_simple_sheet(ws, category):
    """Read AudioAds/InplayAds blocks where each block is identified by platform."""
    expected_providers = set(DEFAULT_AD_EVENT_SIMPLE_PROVIDERS.get(category, ()))
    headings = []

    # The supplied workbook uses merged platform headings such as B2:D2 and
    # F2:H2. Reading only merged headings prevents ad_platform values in the
    # parameter rows from being mistaken for another block.
    for merged_range in ws.merged_cells.ranges:
        if merged_range.min_row != merged_range.max_row or merged_range.min_row > 5:
            continue
        provider = _normalize_default_ad_event_simple_provider(
            ws.cell(merged_range.min_row, merged_range.min_col).value
        )
        if provider in expected_providers:
            headings.append((provider, merged_range.min_row, merged_range.min_col))

    # Keep compatibility with a simple unmerged layout whose platform names
    # are placed in the first few rows.
    if not headings:
        for row in range(1, min(ws.max_row, 3) + 1):
            for column in range(1, ws.max_column + 1):
                provider = _normalize_default_ad_event_simple_provider(ws.cell(row, column).value)
                if provider in expected_providers:
                    headings.append((provider, row, column))

    headings = sorted(set(headings), key=lambda item: (item[1], item[2], item[0]))
    parsed = {provider: [] for provider in DEFAULT_AD_EVENT_SIMPLE_PROVIDERS.get(category, ())}
    if not headings:
        return parsed

    for provider, heading_row, heading_column in headings:
        vertical_boundaries = [
            row
            for other_provider, row, column in headings
            if column == heading_column and row > heading_row
        ]
        horizontal_boundaries = [
            column
            for other_provider, row, column in headings
            if row == heading_row and column > heading_column
        ]
        row_end = min(vertical_boundaries) - 1 if vertical_boundaries else ws.max_row
        column_end = min(horizontal_boundaries) - 1 if horizontal_boundaries else ws.max_column

        for row in range(heading_row + 1, row_end + 1):
            event_name = ws.cell(row, heading_column).value
            if not _is_default_ad_event_name(event_name):
                continue
            event_name = str(event_name).strip()
            if event_name and event_name not in parsed[provider]:
                parsed[provider].append(event_name)

    return parsed


def _read_default_ad_event_simple_config(wb):
    config = _new_default_ad_event_simple_config()
    for ws in wb.worksheets:
        category = _normalize_default_ad_event_simple_category(ws.title)
        if not category:
            continue
        parsed = _read_default_ad_event_simple_sheet(ws, category)
        for provider, event_names in parsed.items():
            config[category][provider].extend(event_names)
    return config


def _default_ad_event_catalog_payload():
    formats = []
    for ad_format in DEFAULT_AD_EVENT_FORMATS:
        event_names = []
        for provider in DEFAULT_AD_EVENT_PROVIDERS:
            for event_name in default_ad_event_config.get(ad_format, {}).get(provider, []):
                if event_name not in event_names:
                    event_names.append(event_name)
        formats.append({
            "key": ad_format,
            "label": DEFAULT_AD_EVENT_FORMAT_LABELS[ad_format],
            "events": [
                {
                    "name": event_name,
                    "providers": [
                        provider
                        for provider in DEFAULT_AD_EVENT_PROVIDERS
                        if event_name in default_ad_event_config.get(ad_format, {}).get(provider, [])
                    ],
                }
                for event_name in event_names
            ],
        })
    return {
        "providers": [
            {"key": provider, "label": DEFAULT_AD_EVENT_PROVIDER_LABELS[provider]}
            for provider in DEFAULT_AD_EVENT_PROVIDERS
        ],
        "formats": formats,
    }


def _default_ad_event_simple_catalog_payload():
    categories = []
    for category in DEFAULT_AD_EVENT_SIMPLE_CATEGORIES:
        providers = [
            {
                "key": provider,
                "label": DEFAULT_AD_EVENT_SIMPLE_PROVIDER_LABELS[provider],
            }
            for provider in DEFAULT_AD_EVENT_SIMPLE_PROVIDERS[category]
            if default_ad_event_simple_config.get(category, {}).get(provider) is not None
        ]
        event_names = []
        for provider in DEFAULT_AD_EVENT_SIMPLE_PROVIDERS[category]:
            for event_name in default_ad_event_simple_config.get(category, {}).get(provider, []):
                if event_name not in event_names:
                    event_names.append(event_name)
        if not event_names:
            continue
        categories.append({
            "key": category,
            "label": DEFAULT_AD_EVENT_SIMPLE_CATEGORY_LABELS[category],
            "providers": providers,
            "events": [
                {
                    "name": event_name,
                    "providers": [
                        provider
                        for provider in DEFAULT_AD_EVENT_SIMPLE_PROVIDERS[category]
                        if event_name in default_ad_event_simple_config.get(category, {}).get(provider, [])
                    ],
                }
                for event_name in event_names
            ],
        })
    return categories


def _default_ad_event_payload_unlocked():
    format_order = {value: index for index, value in enumerate(DEFAULT_AD_EVENT_FORMATS)}
    provider_order = {value: index for index, value in enumerate(DEFAULT_AD_EVENT_PROVIDERS)}
    category_order = {value: index for index, value in enumerate(DEFAULT_AD_EVENT_SIMPLE_CATEGORIES)}
    hits = []
    for device_id, provider, ad_format, event_name in sorted(
        default_ad_event_hits,
        key=lambda item: (
            format_order.get(item[2], 99),
            provider_order.get(item[1], 99),
            _normalize_default_ad_event_name(item[3]),
            str(item[0]),
        ),
    ):
        hits.append({
            "device_id": device_id,
            "provider": provider,
            "ad_format": ad_format,
            "event_name": event_name,
        })
    simple_hits = []
    for device_id, category, provider, event_name in sorted(
        default_ad_event_simple_hits,
        key=lambda item: (
            category_order.get(item[1], 99),
            DEFAULT_AD_EVENT_SIMPLE_PROVIDERS.get(item[1], ()).index(item[2])
            if item[2] in DEFAULT_AD_EVENT_SIMPLE_PROVIDERS.get(item[1], ()) else 99,
            _normalize_default_ad_event_name(item[3]),
            str(item[0]),
        ),
    ):
        simple_hits.append({
            "device_id": device_id,
            "category": category,
            "provider": provider,
            "event_name": event_name,
        })
    payload = _default_ad_event_catalog_payload()
    payload["hits"] = hits
    payload["simple_categories"] = _default_ad_event_simple_catalog_payload()
    payload["simple_hits"] = simple_hits
    return payload


def _default_ad_event_payload():
    with lock:
        return _default_ad_event_payload_unlocked()


def _clear_default_ad_event_history():
    """Clear only runtime ad-event hits; keep the imported profile catalog intact."""
    with lock:
        default_ad_event_hits.clear()
        default_ad_event_simple_hits.clear()


atexit.register(_clear_default_ad_event_history)


def _record_default_ad_event_hit(event_name, actual_params, device_id):
    if is_paused or not isinstance(actual_params, dict):
        return
    provider = _normalize_default_ad_event_provider(actual_params.get("ad_platform"))
    ad_format = _normalize_default_ad_event_format(actual_params.get("ad_format"))
    simple_provider = _normalize_default_ad_event_simple_provider(actual_params.get("ad_platform"))
    event_key = _normalize_default_ad_event_name(event_name)
    if not event_key:
        return

    with lock:
        # Keep coverage independent of the Default Ad Events tab connection.
        # iOS can emit TrackingService events before the tab is opened; the
        # next tab sync should still show those matches.
        changed = False

        if provider and ad_format:
            configured_event = next(
                (
                    configured
                    for configured in default_ad_event_config.get(ad_format, {}).get(provider, [])
                    if _normalize_default_ad_event_name(configured) == event_key
                ),
                None,
            )
            if configured_event:
                hit = (str(device_id or ""), provider, ad_format, configured_event)
                if hit not in default_ad_event_hits:
                    default_ad_event_hits.add(hit)
                    changed = True

        if simple_provider:
            for category in DEFAULT_AD_EVENT_SIMPLE_CATEGORIES:
                configured_event = next(
                    (
                        configured
                        for configured in default_ad_event_simple_config.get(category, {}).get(simple_provider, [])
                        if _normalize_default_ad_event_name(configured) == event_key
                    ),
                    None,
                )
                if not configured_event:
                    continue
                simple_hit = (str(device_id or ""), category, simple_provider, configured_event)
                if simple_hit in default_ad_event_simple_hits:
                    continue
                default_ad_event_simple_hits.add(simple_hit)
                changed = True

        if not changed:
            return
        payload = _default_ad_event_payload_unlocked()
    socketio.emit("update_default_ad_events", payload)


def _normalize_adrevenue_sheet_key(name):
    text = re.sub(r'[^a-z0-9]+', '', str(name or "").lower())
    aliases = {
        "appmetrica": {"appmetrica", "adrevenueappmetrica", "appmetricaadrevenue"},
        "appsflyer": {"appsflyer", "adrevenueappsflyer", "appsflyeradrevenue"},
        "adjust": {"adjust", "adrevenueadjust", "adjustadrevenue"},
        "all": {"adrevenue", "all", "default", "common", "shared"},
    }
    for key, values in aliases.items():
        if text in values:
            return key
    return text


def _read_adrevenue_sheet(ws):
    """Read AdRevenue params from a dedicated sheet with source-specific columns."""
    params_by_source = {"appmetrica": [], "appsflyer": [], "adjust": []}
    source_cols = {"appmetrica": None, "appsflyer": None, "adjust": None}
    header_row = None

    # The adrevenue sheet can have headers on row 1 or row 2.
    # Find the first row near the top that declares source columns.
    for row in range(1, min(ws.max_row, 5) + 1):
        candidate_cols = {"appmetrica": None, "appsflyer": None, "adjust": None}
        for col in range(1, ws.max_column + 1):
            header = _normalize_adrevenue_sheet_key(ws.cell(row, col).value)
            if header in candidate_cols and candidate_cols[header] is None:
                candidate_cols[header] = col
        if any(candidate_cols.values()):
            header_row = row
            source_cols = candidate_cols
            break

    if header_row is None:
        return params_by_source

    for row in range(header_row + 1, ws.max_row + 1):
        for source, col in source_cols.items():
            if not col:
                continue
            raw = ws.cell(row, col).value
            if raw is None:
                continue
            value = str(raw).strip()
            if not value:
                continue
            params_by_source[source].append(value)

    return params_by_source


def load_default_params_config():
    """Load default params, event-specific params, and AdRevenue params from XLSX."""
    global default_params, event_specific_params, active_profile_game_name
    global adrevenue_default_params, adrevenue_source_params
    global default_ad_event_config
    global default_ad_event_simple_config
    path = active_profile_path or DEFAULT_PARAMS_XLSX
    if not path or not os.path.exists(path):
        print(f"INFO: Default params sheet not found: {path}")
        default_params = []
        event_specific_params = {}
        active_profile_game_name = ""
        adrevenue_default_params = []
        adrevenue_source_params = {}
        with lock:
            default_ad_event_config = _new_default_ad_event_config()
            default_ad_event_simple_config = _new_default_ad_event_simple_config()
            default_ad_event_hits.clear()
            default_ad_event_simple_hits.clear()
        return
    try:
        wb = load_workbook(path)
        profile_sheet = wb.active
        if _normalize_default_ad_event_provider(profile_sheet.title):
            profile_sheet = next(
                (
                    ws for ws in wb.worksheets
                    if not _normalize_default_ad_event_provider(ws.title)
                ),
                profile_sheet,
            )
        active_profile_game_name, default_params, event_specific_params = _read_profile_sheet(profile_sheet, allow_default_fill=True)
        parsed_ad_event_config = _read_default_ad_event_config(wb)
        parsed_ad_event_simple_config = _read_default_ad_event_simple_config(wb)
        with lock:
            default_ad_event_config = parsed_ad_event_config
            default_ad_event_simple_config = parsed_ad_event_simple_config
            default_ad_event_hits.clear()
            default_ad_event_simple_hits.clear()

        revenue_defaults = []
        revenue_specific = {}
        revenue_sheet = None
        for ws in wb.worksheets:
            title = _normalize_adrevenue_sheet_key(ws.title)
            if title == "adrevenue":
                revenue_sheet = ws
                break
        if revenue_sheet is None:
            for ws in wb.worksheets[1:]:
                title = _normalize_adrevenue_sheet_key(ws.title)
                if "revenue" in title or title in {"appmetrica", "appsflyer", "all"}:
                    revenue_sheet = ws
                    break

        if revenue_sheet:
            revenue_specific = _read_adrevenue_sheet(revenue_sheet)

        adrevenue_default_params = revenue_defaults
        adrevenue_source_params = revenue_specific
        print(
            f"INFO: Loaded default params: {len(default_params)}; events: {len(event_specific_params)}; "
            f"adrevenue defaults: {len(adrevenue_default_params)}; adrevenue sources: {len(adrevenue_source_params)}"
        )
    except Exception as e:
        print(f"ERROR: Failed to load default params sheet: {e}")
        default_params = []
        event_specific_params = {}
        active_profile_game_name = ""
        adrevenue_default_params = []
        adrevenue_source_params = {}
        with lock:
            default_ad_event_config = _new_default_ad_event_config()
            default_ad_event_simple_config = _new_default_ad_event_simple_config()
            default_ad_event_hits.clear()
            default_ad_event_simple_hits.clear()


def _sanitize_profile_filename(filename):
    name = os.path.basename((filename or "").strip())
    name = name.replace("\\", "_").replace("/", "_")
    if not name.lower().endswith(".xlsx"):
        raise ValueError("Only .xlsx files are supported")
    return name


def _sanitize_ipa_filename(filename):
    name = os.path.basename((filename or "").strip())
    name = name.replace("\\", "_").replace("/", "_")
    if not name.lower().endswith(".ipa"):
        raise ValueError("Only .ipa files are supported")
    return name


def _extract_brightsdk_version_from_ipa(ipa_path):
    if not ipa_path or not os.path.exists(ipa_path):
        return {"app_name": "", "brightsdk_version": "", "skadnetwork_identifiers": []}
    tmp_dir = None
    try:
        tmp_dir = tempfile.mkdtemp(prefix="eventinspector_ipa_")
        with zipfile.ZipFile(ipa_path, "r") as zf:
            zf.extractall(tmp_dir)
        payload_dir = os.path.join(tmp_dir, "Payload")
        if not os.path.isdir(payload_dir):
            return {"app_name": "", "brightsdk_version": "", "skadnetwork_identifiers": []}
        for app_name in os.listdir(payload_dir):
            app_dir = os.path.join(payload_dir, app_name)
            if not app_name.endswith(".app") or not os.path.isdir(app_dir):
                continue
            app_display_name = ""
            app_bundle_name = ""
            skadnetwork_identifiers = []
            app_plist_path = os.path.join(app_dir, "Info.plist")
            if os.path.exists(app_plist_path):
                with open(app_plist_path, "rb") as f:
                    app_plist = plistlib.load(f)
                app_display_name = str(app_plist.get("CFBundleDisplayName") or "").strip()
                app_bundle_name = str(app_plist.get("CFBundleName") or "").strip()
                # SKAdNetworkItems belongs to the app's Info.plist. Do not
                # read the separate BrightSDK framework plist for this list.
                for item in app_plist.get("SKAdNetworkItems") or []:
                    if not isinstance(item, dict):
                        continue
                    identifier = str(item.get("SKAdNetworkIdentifier") or "").strip()
                    if identifier:
                        skadnetwork_identifiers.append(identifier)
            for root, _dirs, files in os.walk(app_dir):
                if os.path.basename(root) == "brdsdk.framework":
                    plist_path = os.path.join(root, "Info.plist")
                    if not os.path.exists(plist_path):
                        continue
                    with open(plist_path, "rb") as f:
                        plist_data = plistlib.load(f)
                    version = str(plist_data.get("CFBundleShortVersionString") or "").strip()
                    return {
                        "app_name": app_display_name or app_bundle_name or app_name[:-4],
                        "brightsdk_version": version,
                        "skadnetwork_identifiers": skadnetwork_identifiers,
                    }
            # Keep app metadata useful even when the IPA has no BrightSDK
            # framework, while still reporting the app plist SKAdNetwork list.
            if app_display_name or app_bundle_name or skadnetwork_identifiers:
                return {
                    "app_name": app_display_name or app_bundle_name or app_name[:-4],
                    "brightsdk_version": "",
                    "skadnetwork_identifiers": skadnetwork_identifiers,
                }
        return {"app_name": "", "brightsdk_version": "", "skadnetwork_identifiers": []}
    finally:
        if tmp_dir and os.path.isdir(tmp_dir):
            shutil.rmtree(tmp_dir, ignore_errors=True)


def _list_profile_names():
    try:
        files = [
            p.name for p in Path(PROFILE_DIR).glob("*.xlsx")
            if p.is_file()
        ]
        return sorted(files, key=lambda x: x.lower())
    except Exception:
        return []


def _ensure_default_profile_seed():
    source = DEFAULT_PARAMS_XLSX
    if not source or not os.path.exists(source):
        return
    target = os.path.join(PROFILE_DIR, os.path.basename(source))
    if os.path.abspath(source) == os.path.abspath(target):
        return
    if not os.path.exists(target):
        try:
            shutil.copyfile(source, target)
        except Exception as e:
            print(f"WARNING: Failed to seed default profile: {e}")


def _set_active_profile(profile_name=None):
    global active_profile_name, active_profile_path, profile_revision
    _ensure_default_profile_seed()
    names = _list_profile_names()
    if not names:
        active_profile_name = None
        active_profile_path = None
        load_default_params_config()
        profile_revision += 1
        return False

    selected = None
    if profile_name:
        clean = _sanitize_profile_filename(profile_name)
        if clean in names:
            selected = clean

    if not selected:
        preferred = os.path.basename(DEFAULT_PARAMS_XLSX) if DEFAULT_PARAMS_XLSX else None
        if preferred in names:
            selected = preferred
        else:
            selected = names[0]

    active_profile_name = selected
    active_profile_path = os.path.join(PROFILE_DIR, selected)
    load_default_params_config()
    profile_revision += 1
    return True


def _profile_payload():
    return {
        "profiles": _list_profile_names(),
        "current_profile": active_profile_name,
        "profile_revision": profile_revision,
        "game_name": active_profile_game_name,
        "profile_dir": PROFILE_DIR,
        "default_event_names": sorted(event_specific_params.keys()),
        "default_ad_event_data": _default_ad_event_payload(),
    }


def _emit_profile_runtime_refresh():
    """Re-render every tab that derives results from the active profile."""
    with lock:
        validator_results.clear(); validator_pending.clear()
        _clear_record_dedup("validator")
    _apply_specific_filter_and_emit()
    _apply_adrevenue_filter_and_emit()
    socketio.emit('update_validator_table', [])
    socketio.emit('profile_updated', _profile_payload())

def _levenshtein_distance_limit(a, b, limit=2):
    """Compute Levenshtein distance with early exit if > limit."""
    if a == b:
        return 0
    if not a or not b:
        return max(len(a), len(b))
    if abs(len(a) - len(b)) > limit:
        return limit + 1

    # Initialize previous row
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        curr = [i]
        min_in_row = curr[0]
        for j, cb in enumerate(b, 1):
            cost = 0 if ca == cb else 1
            curr_val = min(
                prev[j] + 1,      # deletion
                curr[j - 1] + 1,  # insertion
                prev[j - 1] + cost  # substitution
            )
            curr.append(curr_val)
            if curr_val < min_in_row:
                min_in_row = curr_val
        if min_in_row > limit:
            return limit + 1
        prev = curr
    return prev[-1]

# --- GIAO DIỆN WEB (HTML/JS) ---
HTML_TEMPLATE = """
<!DOCTYPE html>
<html lang="vi" data-ui-zoom="{{ ui_zoom }}" style="font-size: {{ ui_zoom_px }}px;"{% if ui_dark %} class="dark"{% endif %}>
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <link rel="icon" href="data:,"> <!-- Fix lỗi Favicon 404 -->
    <title>Event Inspector v2.6.0 (17)</title>
    <script src="https://cdn.tailwindcss.com"></script>
    <script src="https://cdnjs.cloudflare.com/ajax/libs/socket.io/4.7.4/socket.io.js"></script>
    <style>
        body { font-family: 'Inter', sans-serif; }
        .log-cell { max-width: 500px; word-wrap: break-word; font-family: monospace; font-size: 0.75rem; color: #6b7280; }
        .message-cell { white-space: pre-wrap; overflow-wrap: anywhere; word-break: break-word; }
        #packageLogTable { table-layout: fixed; width: 100%; }
        #packageLogTable col.col-time { width: 110px; }
        #packageLogTable col.col-tag { width: 90px; }
        .details-cell { font-family: monospace; font-size: 0.8rem; line-height: 1.4; min-width: 260px; max-width: 640px; white-space: normal; overflow-wrap: anywhere; word-break: break-word; }
        .tag-cell { max-width: 90px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
        .tag-header { max-width: 90px; }
        .time-cell { white-space: nowrap; width: 1%; max-width: 110px; font-size: 0.75rem; }
        .time-header { white-space: nowrap; width: 1%; max-width: 110px; }
        .resizable { position: relative; }
        .resizer {
            position: absolute;
            right: -3px;
            top: 0;
            width: 12px;
            height: 100%;
            cursor: col-resize;
            user-select: none;
            z-index: 20;
        }
        .resizer:hover { background: rgba(59, 130, 246, 0.15); }
        #packageLogTableBody tr.selected, #packageHistoryTableBody tr.selected { background-color: #bfdbfe !important; }
        /* Live Package Log: virtualized, one line per row (double-click shows the full record). */
        #packageLogTableLive { table-layout: fixed; width: 100%; }
        #packageLogTableLive th.col-time { width: 92px; }
        #packageLogTableLive th.col-tag { width: 140px; }
        #packageLogTableLive thead th { padding-top: 4px; padding-bottom: 4px; font-size: 11px; }
        /* Compact rows: 10px text, 18px rows (the virtual scroller measures the real height). */
        #packageLogTableBody tr.package-log-row { height: 18px; }
        #packageLogTableBody tr.package-log-row td {
            white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
            padding-top: 0; padding-bottom: 0; height: 18px; line-height: 18px; font-size: 10px;
            border-bottom: 1px solid #f3f4f6; box-sizing: border-box;
        }
        #packageLogTableBody tr.package-log-spacer td { padding: 0; border: 0; }
        #packageNewRowsBtn { position: absolute; right: 24px; bottom: 16px; z-index: 20; }
        .resizer.disabled { cursor: not-allowed; background: transparent; }
        .details-cell pre { margin: 0; white-space: pre-wrap; overflow-wrap: anywhere; word-break: break-word; }
        .adrevenue-panel { border: 1px solid #e5e7eb; background: #f9fafb; border-radius: 0.5rem; padding: 0.5rem; }
        .adrevenue-details-panel { max-height: none; overflow: visible; }
        .adrevenue-details-panel pre { margin: 0 !important; background: transparent !important; border: 0 !important; padding: 0 !important; border-radius: 0 !important; overflow: visible !important; }
        .adrevenue-raw-panel { height: 16rem; overflow: auto; white-space: pre-wrap; overflow-wrap: anywhere; word-break: break-word; }
        .price-rotation-details,
        .price-rotation-details * {
            user-select: text !important;
            -webkit-user-select: text !important;
            cursor: text;
        }
        .installation-id-value {
            user-select: text !important;
            -webkit-user-select: text !important;
            cursor: text;
        }
        /* Bright/SKAds: the comparison takes the rest of the window and scrolls inside;
           in a very short window it keeps 20rem and the tab itself scrolls. */
        #tabContentBrightSDK { height: 100%; }
        #brightSkadCard, #brightSkadLayout, #brightSkadCompare { display: flex; flex-direction: column; }
        #brightSkadCard { min-height: 100%; }
        #brightSkadLayout { flex: 1 1 auto; min-height: 0; }
        #brightSkadLayout > * { flex-shrink: 0; }
        #brightSkadCompare { flex: 1 0 20rem; height: 0; min-height: 20rem; }
        #brightSkadCompare > * { flex-shrink: 0; }
        #brightSkadCompareScroll { flex: 1 1 0; min-height: 0; overflow: auto; }
        #logDetailContent, #logDetailContent * { user-select: text; -webkit-user-select: text; }
        @keyframes pulse { 50% { opacity: .6; } }
        .animate-pulse-green { animation: pulse 2s cubic-bezier(0.4, 0, 0.6, 1) infinite; }
        .animate-record { animation: pulse 1.5s infinite; }
        .tab-btn { transition: all 0.2s ease-in-out; }
        .tab-btn.active { border-color: #4f46e5; color: #4f46e5; background-color: #eef2ff; }
        .log-row.selected { background-color: #dbeafe; }
        .log-cell,
        .details-cell,
        .details-cell *,
        #loadAdsTableBody td,
        #loadAdsExtTableBody td,
        #validatorTableBody td,
        #specificEventTableBody td,
        #adRevenueTableBody td,
        #callbackAdTableBody td,
        #sdkCheckTableBody td,
        /* Default Config results: the desktop window (pywebview) turns text selection off
           for the whole page, so drag-select is turned back on here. */
        #configCheckResults,
        #configCheckResults * {
            user-select: text;
            -webkit-user-select: text;
        }
        
        /* Custom scrollbar for pre blocks */
        pre::-webkit-scrollbar { height: 6px; width: 6px; }
        pre::-webkit-scrollbar-thumb { background: #cbd5e1; border-radius: 3px; }
        pre::-webkit-scrollbar-track { background: #f1f5f9; }

        /* Performance tab */
        .perf-tile { border: 1px solid #e5e7eb; border-radius: 0.5rem; padding: 0.5rem 0.75rem; background: #f9fafb; }
        .perf-tile-label { font-size: 0.7rem; color: #6b7280; font-weight: 600; }
        .perf-tile-value { font-size: 1.25rem; color: #111827; font-weight: 700; font-variant-numeric: tabular-nums; }
        .perf-chart-wrap { position: relative; }
        .perf-chart { display: block; width: 100%; }
        .perf-help-btn { display: inline-flex; align-items: center; justify-content: center; width: 15px; height: 15px; margin-left: 4px; border-radius: 9999px; border: 1px solid #cbd5e1; background: #ffffff; color: #64748b; font-size: 10px; font-weight: 700; line-height: 1; cursor: pointer; vertical-align: middle; flex-shrink: 0; }
        .perf-help-btn:hover, .perf-help-btn[aria-expanded="true"] { border-color: #4f46e5; color: #4f46e5; background: #eef2ff; }
        #perfHelpPop { position: fixed; z-index: 60; max-width: 300px; background: #ffffff; border: 1px solid #e5e7eb; border-radius: 0.5rem; box-shadow: 0 8px 24px rgba(0,0,0,0.12); padding: 0.55rem 0.7rem; font-size: 0.75rem; line-height: 1.45; color: #374151; }
        #perfHelpPop .perf-help-title { font-weight: 700; color: #111827; margin-bottom: 0.2rem; }
        .perf-tooltip { position: absolute; z-index: 5; min-width: 150px; pointer-events: none; background: #ffffff; border: 1px solid #e5e7eb; border-radius: 0.5rem; box-shadow: 0 4px 12px rgba(0,0,0,0.08); padding: 0.4rem 0.6rem; font-size: 0.72rem; line-height: 1.4; }

        /* Full-window layout: the visible tab fills the space below the tab bar */
        #tabScrollArea { display: flex; flex-direction: column; }
        #tabScrollArea > [id^="tabContent"]:not(.hidden) { flex: 1 0 auto; display: flex; flex-direction: column; }
        #tabScrollArea > [id^="tabContent"]:not(.hidden) > div:last-child { flex: 1 0 auto; }
        /* Dark mode: <html class="dark"> (Dark Mode button, saved in ui_settings.json).
           The markup uses fixed Tailwind colors, so the dark look overrides those
           utilities here; solid buttons (indigo/blue/amber/red...) keep their color. */
        .theme-switch { height: 2.5rem; padding: 0 0.25rem; cursor: pointer; }
        .theme-switch-track { position: relative; width: 2.25rem; height: 1.25rem; border-radius: 9999px; background: #cbd5e1; transition: background-color 0.15s; }
        .theme-switch-thumb { position: absolute; top: 2px; left: 2px; width: calc(1.25rem - 4px); height: calc(1.25rem - 4px); border-radius: 9999px; background: #ffffff; box-shadow: 0 1px 2px rgba(0,0,0,0.3); transition: transform 0.15s; }
        .theme-switch[aria-checked="true"] .theme-switch-track { background: #4f46e5; }
        .theme-switch[aria-checked="true"] .theme-switch-thumb { transform: translateX(1rem); }
        .theme-switch-state { min-width: 1.75rem; text-align: left; }
        .theme-switch:focus-visible { outline: 2px solid #6366f1; outline-offset: 2px; border-radius: 0.375rem; }
        :root {
            --perf-chart-axis: #cbd5e1; --perf-chart-grid: #eef0f3; --perf-chart-muted: #6b7280;
            --perf-chart-label: #374151; --perf-chart-surface: #ffffff;
        }
        html.dark {
            color-scheme: dark;
            --dk-page: #111318; --dk-surface: #1a1d23; --dk-surface-2: #20242b; --dk-surface-3: #272c34; --dk-surface-4: #313742;
            --dk-line: #2f3540; --dk-line-strong: #3e4551;
            --dk-text-strong: #e6e8eb; --dk-text: #cdd2d9; --dk-text-2: #aab1bb; --dk-text-3: #8b929d; --dk-text-4: #6f7680; --dk-text-5: #535a64;
            --perf-chart-axis: #3e4551; --perf-chart-grid: #262b33; --perf-chart-muted: #8b929d;
            --perf-chart-label: #cdd2d9; --perf-chart-surface: #1a1d23;
        }
        html.dark body { background-color: var(--dk-page) !important; color: var(--dk-text); }
        html.dark .bg-white { background-color: var(--dk-surface); }
        html.dark .bg-gray-50, html.dark .bg-slate-50 { background-color: var(--dk-surface-2); }
        html.dark .bg-gray-100, html.dark .bg-slate-100 { background-color: var(--dk-surface-3); }
        html.dark .bg-gray-200, html.dark .bg-slate-200 { background-color: var(--dk-surface-4); }
        html.dark .hover\\:bg-gray-50:hover, html.dark .hover\\:bg-slate-100:hover, html.dark .hover\\:bg-gray-100:hover { background-color: var(--dk-surface-3); }
        html.dark .hover\\:bg-gray-200:hover, html.dark .hover\\:bg-slate-200:hover { background-color: var(--dk-surface-4); }
        html.dark .hover\\:bg-gray-300:hover, html.dark .hover\\:bg-slate-300:hover { background-color: var(--dk-line-strong); }
        html.dark .text-gray-900, html.dark .text-gray-800, html.dark .text-slate-800, html.dark .hover\\:text-gray-800:hover { color: var(--dk-text-strong); }
        html.dark .text-gray-700, html.dark .text-slate-700 { color: var(--dk-text); }
        html.dark .text-gray-600, html.dark .text-slate-600 { color: var(--dk-text-2); }
        html.dark .text-gray-500, html.dark .text-slate-500 { color: var(--dk-text-3); }
        html.dark .text-gray-400 { color: var(--dk-text-4); }
        html.dark .text-gray-300 { color: var(--dk-text-5); }
        /* Plain borders take the theme line; colored border utilities below still win. */
        :where(html.dark) :is(.border, .border-t, .border-b, .border-l, .border-r, .border-x, .border-y, .border-2, .divide-y > *, .divide-x > *, th, td) { border-color: var(--dk-line); }
        html.dark .border-gray-200, html.dark .border-slate-200 { border-color: var(--dk-line); }
        /* Same selector shape as Tailwind's divide utilities, so the dark line wins. */
        html.dark :is(.divide-y, .divide-x, .divide-gray-200) > :not([hidden]) ~ :not([hidden]) { border-color: var(--dk-line); }
        html.dark .border-gray-300, html.dark .border-slate-300 { border-color: var(--dk-line-strong); }
        html.dark .shadow-md, html.dark .shadow-sm, html.dark .shadow-xl { --tw-shadow-color: rgba(0, 0, 0, 0.5); }
        /* Tinted badges and panels */
        html.dark .bg-indigo-50 { background-color: rgba(99, 102, 241, 0.12); }
        html.dark .bg-indigo-100, html.dark .hover\\:bg-indigo-50:hover { background-color: rgba(99, 102, 241, 0.22); }
        html.dark .hover\\:bg-indigo-100:hover, html.dark .hover\\:bg-indigo-200:hover { background-color: rgba(99, 102, 241, 0.32); }
        html.dark .bg-red-50 { background-color: rgba(239, 68, 68, 0.12); }
        html.dark .hover\\:bg-red-50:hover, html.dark .hover\\:bg-red-100:hover { background-color: rgba(239, 68, 68, 0.22); }
        html.dark .bg-amber-50 { background-color: rgba(245, 158, 11, 0.12); }
        html.dark .hover\\:bg-amber-100:hover { background-color: rgba(245, 158, 11, 0.22); }
        html.dark .border-indigo-100, html.dark .border-indigo-200 { border-color: rgba(129, 140, 248, 0.35); }
        html.dark .hover\\:border-indigo-300:hover { border-color: rgba(129, 140, 248, 0.6); }
        html.dark .border-red-200, html.dark .border-red-300 { border-color: rgba(248, 113, 113, 0.4); }
        html.dark .border-amber-200, html.dark .border-amber-300, html.dark .border-amber-400 { border-color: rgba(251, 191, 36, 0.4); }
        /* Colored text, lifted for contrast on the dark surface */
        html.dark .text-indigo-600, html.dark .text-indigo-700 { color: #a5b4fc; }
        html.dark .text-indigo-900, html.dark .hover\\:text-indigo-800:hover { color: #c7d2fe; }
        html.dark .text-red-500, html.dark .text-red-600, html.dark .text-red-700 { color: #f87171; }
        html.dark .text-green-600, html.dark .text-green-700 { color: #4ade80; }
        html.dark .text-emerald-700 { color: #34d399; }
        html.dark .text-orange-500, html.dark .text-orange-600 { color: #fb923c; }
        html.dark .text-amber-500, html.dark .text-amber-600, html.dark .text-amber-700 { color: #fbbf24; }
        html.dark .text-amber-800, html.dark .text-amber-900 { color: #fcd34d; }
        html.dark .text-purple-700 { color: #c084fc; }
        html.dark .text-blue-600 { color: #60a5fa; }
        html.dark .text-cyan-600 { color: #22d3ee; }
        /* Form fields without their own background */
        html.dark :is(input:not([type="checkbox"]):not([type="radio"]):not([type="range"]), select, textarea) { background-color: var(--dk-surface-2); color: var(--dk-text-strong); border-color: var(--dk-line-strong); }
        html.dark ::placeholder { color: var(--dk-text-4); }
        /* Custom stylesheet colors above */
        html.dark .log-cell { color: var(--dk-text-3); }
        html.dark #packageLogTableBody tr.package-log-row td { border-bottom-color: var(--dk-surface-3); }
        html.dark #packageLogTableBody tr.selected, html.dark #packageHistoryTableBody tr.selected { background-color: rgba(59, 130, 246, 0.35) !important; }
        html.dark .log-row.selected { background-color: rgba(59, 130, 246, 0.25); }
        html.dark .tab-btn.active { border-color: #818cf8; color: #a5b4fc; background-color: rgba(99, 102, 241, 0.16); }
        html.dark .adrevenue-panel, html.dark .perf-tile { border-color: var(--dk-line); background: var(--dk-surface-2); }
        html.dark .perf-tile-label { color: var(--dk-text-3); }
        html.dark .perf-tile-value { color: var(--dk-text-strong); }
        html.dark .perf-help-btn { border-color: var(--dk-line-strong); background: var(--dk-surface); color: var(--dk-text-3); }
        html.dark .perf-help-btn:hover, html.dark .perf-help-btn[aria-expanded="true"] { border-color: #818cf8; color: #a5b4fc; background: rgba(99, 102, 241, 0.16); }
        html.dark #perfHelpPop, html.dark .perf-tooltip { background: var(--dk-surface-2); border-color: var(--dk-line-strong); color: var(--dk-text); }
        html.dark #perfHelpPop .perf-help-title { color: var(--dk-text-strong); }
        html.dark pre::-webkit-scrollbar-thumb { background: var(--dk-line-strong); }
        html.dark pre::-webkit-scrollbar-track { background: var(--dk-surface-2); }
        /* Black wordmark: flip its lightness so it reads on the dark page, hues kept. */
        html.dark .indiez-logo { filter: invert(1) hue-rotate(180deg); }
        html.dark .theme-switch[aria-checked="true"] .theme-switch-track { background: #6366f1; }
    </style>
</head>
<body class="bg-gray-100 text-gray-800 h-screen overflow-hidden">

    <div id="appShell" class="w-full max-w-none p-3 sm:p-4 lg:p-6 h-full flex flex-col">
        <!-- HEADER -->
        <div id="appHeader" class="bg-white rounded-xl shadow-md p-4 mb-4 flex-shrink-0{% if ui_hide_top %} hidden{% endif %}">
            <div class="flex justify-between items-center flex-wrap gap-4">
                <div class="flex items-center gap-3">
                    <div>
                        <div class="flex items-center gap-2.5">
                            <h1 class="text-xl font-bold text-gray-700">Event Inspector</h1>
                            <span class="text-xs font-semibold bg-indigo-100 text-indigo-700 px-2 py-1 rounded-full">v2.6.0 (17)</span>
                        </div>
                        <p class="text-sm text-gray-500">Integrates Load Ads & Event Validation.</p>
                    </div>
                    <div class="flex items-center gap-2">
                    <button id="restartAppBtn" class="bg-blue-500 hover:bg-blue-600 text-white text-sm font-semibold py-2 px-3 rounded-lg transition-colors shadow-sm">Check Update</button>
                    <button id="manualRestartBtn" class="bg-slate-500 hover:bg-slate-600 text-white text-sm font-semibold py-2 px-3 rounded-lg transition-colors shadow-sm">Restart</button>
                    <div id="uiZoomControls" class="flex items-center border border-slate-300 rounded-lg overflow-hidden shadow-sm bg-white text-slate-700 text-sm font-semibold" title="Text size (Ctrl/Cmd − / = / 0)">
                        <button id="uiZoomOut" type="button" class="px-2.5 py-2 hover:bg-slate-100" title="Smaller text (Ctrl/Cmd −)">A−</button>
                        <button id="uiZoomReset" type="button" class="px-2 py-2 border-x border-slate-300 hover:bg-slate-100 min-w-[3.5rem]" title="Reset to the default size (Ctrl/Cmd 0)">{{ (ui_zoom * 100)|round|int }}%</button>
                        <button id="uiZoomIn" type="button" class="px-2.5 py-2 hover:bg-slate-100" title="Larger text (Ctrl/Cmd =)">A+</button>
                    </div>
                    <button id="platformBtn" class="bg-white hover:bg-gray-50 text-slate-700 border border-slate-300 text-sm font-semibold py-2 px-3 rounded-lg transition-colors shadow-sm">Platform: Android</button>
                    <div id="installationIdPanel" class="min-w-[300px] max-w-[420px] bg-slate-50 border border-slate-200 rounded-lg px-3 py-2 shadow-sm">
                        <div class="flex items-start justify-between gap-3">
                            <div class="min-w-0 flex-1">
                                <div id="installationIdGame" class="text-xs font-semibold text-slate-700 truncate">-</div>
                                <label class="flex items-center gap-1 mt-1 min-w-0 text-[11px] text-slate-500 font-mono">
                                    <span class="shrink-0">Installation ID:</span>
                                    <input id="installationIdValue" type="text" readonly value="" placeholder="-" aria-label="Installation ID" class="installation-id-value min-w-0 flex-1 bg-transparent border-0 p-0 text-[11px] text-slate-500 font-mono leading-4 focus:outline-none focus:ring-0">
                                </label>
                            </div>
                            <button id="copyInstallationIdBtn" type="button" class="shrink-0 text-[11px] font-semibold px-2 py-1 rounded border border-slate-300 bg-white hover:bg-slate-100 text-slate-700">Copy</button>
                        </div>
                    </div>
                </div>
                </div>
                <div class="flex items-center gap-4">
                    <div class="flex items-center gap-2">
                        <button id="pauseBtn" class="text-sm font-semibold py-2 px-3 rounded-lg transition-colors shadow-sm bg-yellow-500 hover:bg-yellow-600 text-white">Pause</button>
                        <button id="clearAllBtn" class="text-sm font-semibold py-2 px-3 rounded-lg transition-colors shadow-sm bg-red-500 hover:bg-red-600 text-white">Clear All</button>
                    </div>
                    <div class="text-right p-2.5 rounded-lg bg-gray-50 border min-w-[360px] max-w-[520px]">
                        <div class="flex items-center justify-between gap-3 mb-1 border-b pb-1">
                            <p class="text-sm font-semibold text-gray-700">Connected Devices:</p>
                            <button id="openDeviceNamesBtn" type="button" class="text-xs font-semibold text-indigo-600 hover:underline" title="Xem danh sách device và thêm ID + tên">+ Add device</button>
                        </div>
                        <div id="deviceList" class="text-sm text-gray-600 whitespace-nowrap overflow-hidden text-ellipsis">
                             <p class="text-orange-500">WAITING...</p>
                        </div>
                    </div>
                     <div>
                        <label for="deviceFilter" class="block text-xs font-medium text-gray-700">Filter by Device:</label>
                        <select id="deviceFilter" class="mt-1 block w-full pl-3 pr-10 py-1.5 text-sm border-gray-300 focus:outline-none focus:ring-indigo-500 focus:border-indigo-500 rounded-md">
                            <option value="all">All Devices</option>
                        </select>
                    </div>
                </div>
            </div>
        </div>

        <div id="platformModal" class="fixed inset-0 z-50 hidden items-center justify-center bg-black/40 px-4">
            <div class="bg-white rounded-xl shadow-xl border w-full max-w-md p-5">
                <h2 class="text-lg font-bold text-slate-800 mb-2">Select Platform</h2>
                <div class="grid grid-cols-1 sm:grid-cols-2 gap-3 mt-4">
                    <button data-platform-choice="android" class="platform-choice-btn rounded-lg border border-slate-200 bg-slate-50 hover:bg-indigo-50 hover:border-indigo-300 text-slate-800 font-semibold py-4 px-4 transition-colors">Android</button>
                    <button data-platform-choice="ios" class="platform-choice-btn rounded-lg border border-slate-200 bg-slate-50 hover:bg-indigo-50 hover:border-indigo-300 text-slate-800 font-semibold py-4 px-4 transition-colors">iOS</button>
                </div>
            </div>
        </div>

        <!-- TABS & ACTIONS -->
        <div class="mb-3 flex-shrink-0">
            <div class="flex justify-between items-end border-b border-gray-200">
                <div class="flex flex-wrap">
                    <button id="tabBtnLoadAdsExt" class="tab-btn active text-sm font-semibold py-2 px-4 -mb-px border-b-2 border-transparent" onclick="switchTab('LoadAdsExt')">Load Ads</button>
                    
                    <button id="tabBtnValidator" class="tab-btn text-sm font-semibold py-2 px-4 -mb-px border-b-2 border-transparent" onclick="switchTab('Validator')">Default Events/Params</button>
                    <button id="tabBtnDefaultAdEvents" class="tab-btn text-sm font-semibold py-2 px-4 -mb-px border-b-2 border-transparent" onclick="switchTab('DefaultAdEvents')">Default Ad Events</button>
                    <button id="tabBtnSpecific" class="tab-btn text-sm font-semibold py-2 px-4 -mb-px border-b-2 border-transparent" onclick="switchTab('Specific')">Specific Validator</button>
                    <button id="tabBtnAdRevenue" class="tab-btn text-sm font-semibold py-2 px-4 -mb-px border-b-2 border-transparent" onclick="switchTab('AdRevenue')">Revenue</button>
                    <button id="tabBtnCallbackAd" class="tab-btn text-sm font-semibold py-2 px-4 -mb-px border-b-2 border-transparent" onclick="switchTab('CallbackAd')">CallBack & Ads</button>
                    <button id="tabBtnPriceRotation" class="tab-btn text-sm font-semibold py-2 px-4 -mb-px border-b-2 border-transparent" onclick="switchTab('PriceRotation')">Bidding</button>
                    <button id="tabBtnSdkCheck" class="tab-btn text-sm font-semibold py-2 px-4 -mb-px border-b-2 border-transparent" onclick="switchTab('SdkCheck')">SDK Check</button>
                    <button id="tabBtnDefaultConfig" class="tab-btn text-sm font-semibold py-2 px-4 -mb-px border-b-2 border-transparent" onclick="switchTab('DefaultConfig')">Default Config</button>
                    <button id="tabBtnBrightSDK" class="tab-btn text-sm font-semibold py-2 px-4 -mb-px border-b-2 border-transparent" onclick="switchTab('BrightSDK')">Bright/SKAds</button>
                    <button id="tabBtnPackage" class="tab-btn text-sm font-semibold py-2 px-4 -mb-px border-b-2 border-transparent" onclick="switchTab('Package')">Package Logcat</button>
                    <button id="tabBtnServicesChecker" class="tab-btn text-sm font-semibold py-2 px-4 -mb-px border-b-2 border-transparent" onclick="switchTab('ServicesChecker')">Services Checker</button>
                    <button id="tabBtnPerformance" class="tab-btn text-sm font-semibold py-2 px-4 -mb-px border-b-2 border-transparent" onclick="switchTab('Performance')">Performance</button>
                </div>
                <button id="toggleTopBtn" type="button" class="shrink-0 mb-1 ml-2 text-xs font-semibold py-1.5 px-3 rounded-md border border-slate-300 bg-white text-slate-700 hover:bg-slate-100 shadow-sm" title="Hide or show the top bar to give the tables more room">{% if ui_hide_top %}Show Top{% else %}Hide Top{% endif %}</button>
            </div>
        </div>

        <!-- CONTENT -->
        <div id="tabScrollArea" class="flex-grow overflow-auto">

            <!-- TAB 1: Load Ads -->
            <div id="tabContentLoadAds" class="hidden">
                 <div class="bg-white rounded-xl shadow-md p-4">
                    <div class="flex items-center gap-2 bg-gray-50 p-2.5 rounded-lg border mb-3">
                        <span class="text-sm font-semibold text-gray-700">Record Load Ads:</span>
                        <input type="text" id="sheetName_LoadAds" placeholder="Tên Sheet..." class="border p-2 rounded text-sm w-48 outline-none">
                        <button id="btnRecord_LoadAds" onclick="toggleRecord('LoadAds')" class="bg-indigo-600 hover:bg-indigo-700 text-white font-semibold py-2 px-3 rounded shadow text-xs">Start Record</button>
                        <a id="btnOpenSheet_LoadAds" href="{{ load_ads_sheet_url }}" target="_blank" rel="noopener" onclick="return openLoadAdsSheet(event)" class="bg-emerald-600 hover:bg-emerald-700 text-white font-semibold py-2 px-3 rounded shadow text-xs no-underline">Open Sheet</a>
                    </div>

                    <div class="overflow-x-auto">
                        <table id="packageLogTable" class="min-w-full bg-white">
                            <colgroup>
                                <col style="width:88px">
                                <col style="width:100px">
                                <col style="width:112px">
                                <col style="width:96px">
                                <col>
                            </colgroup>
                            <thead class="bg-gray-50 sticky top-0 z-10">
                                <tr>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Device</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-2 border-b">Provider</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Ad_network</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Format</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Raw Log</th>
                                </tr>
                            </thead>
                            <tbody id="loadAdsTableBody" class="divide-y divide-gray-200"></tbody>
                        </table>
                    </div>
                </div>
            </div>

            <!-- TAB 2: Load Ads -->
            <div id="tabContentLoadAdsExt">
                 <div class="bg-white rounded-xl shadow-md p-4">
                    <div class="flex items-center gap-2 bg-gray-50 p-2.5 rounded-lg border mb-3">
                        <span class="text-sm font-semibold text-gray-700">Record Load Ads:</span>
                        <input type="text" id="sheetName_LoadAdsExt" placeholder="Tên Sheet..." class="border p-2 rounded text-sm w-48 outline-none">
                        <button id="btnRecord_LoadAdsExt" onclick="toggleRecord('LoadAdsExt')" class="bg-indigo-600 hover:bg-indigo-700 text-white font-semibold py-2 px-3 rounded shadow text-xs">Start Record</button>
                        <a id="btnOpenSheet_LoadAdsExt" href="{{ load_ads_sheet_url }}" target="_blank" rel="noopener" onclick="return openLoadAdsSheet(event)" class="bg-emerald-600 hover:bg-emerald-700 text-white font-semibold py-2 px-3 rounded shadow text-xs no-underline">Open Sheet</a>
                    </div>

                    <div class="overflow-x-auto">
                        <table class="min-w-full w-full bg-white table-fixed">
                            <colgroup>
                                <col style="width:88px">
                                <col style="width:100px">
                                <col style="width:96px">
                                <col style="width:112px">
                                <col>
                            </colgroup>
                            <thead class="bg-gray-50 sticky top-0 z-10">
                                <tr>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-2 border-b">Device</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-2 border-b">Provider</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-2 border-b">Ad_network</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-2 border-b">Format</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Raw Log</th>
                                </tr>
                            </thead>
                            <tbody id="loadAdsExtTableBody" class="divide-y divide-gray-200"></tbody>
                        </table>
                    </div>
                </div>
            </div>

            <!-- TAB 3: Validator -->
            <div id="tabContentValidator" class="hidden">
                <div class="bg-white rounded-xl shadow-md p-4 mb-4">
                    <div class="grid grid-cols-1 lg:grid-cols-3 gap-4">
                        <div class="lg:col-span-1">
                            <div class="space-y-3">
                                <div>
                                    <div class="flex items-center gap-2 mb-1.5">
                                        <label for="profileSelect" class="text-[11px] font-medium text-gray-700">Game Profile:</label>
                                        <p id="profileGameText" class="text-[11px] font-medium text-indigo-700"></p>
                                    </div>
                                    <div class="space-y-2">
                                        <select id="profileSelect" class="w-full h-9 px-3 border rounded-md shadow-sm text-xs"></select>
                                        <input type="file" id="profileFileInput" accept=".xlsx" class="hidden">
                                        <div class="flex flex-wrap items-center gap-3">
                                            <button id="importProfileBtn" class="bg-slate-700 hover:bg-slate-800 text-white font-medium text-xs px-3 rounded-lg h-9 min-w-[116px]">Import Profile</button>
                                            <button id="reloadProfileBtn" class="bg-slate-200 hover:bg-slate-300 text-gray-800 font-medium text-xs px-3 rounded-lg h-9 min-w-[116px]">Reload Profile</button>
                                            <button id="openProfileFolderBtn" class="bg-slate-100 hover:bg-slate-200 text-slate-700 font-medium text-xs px-3 rounded-lg h-9 min-w-[72px]" title="Open profile folder">Open Folder</button>
                                        </div>
                                    </div>
                                </div>
                                <div class="grid grid-cols-1 sm:grid-cols-2 gap-3">
                                    <div>
                                        <label for="validatorEventFilterInput" class="block text-[11px] font-medium text-gray-700 mb-1">Filter by Event Name:</label>
                                        <input type="text" id="validatorEventFilterInput" class="w-full h-9 px-3 border rounded-md shadow-sm text-xs" placeholder="Type to filter events...">
                                    </div>
                                    <div>
                                        <label for="validatorRawFilterInput" class="block text-[11px] font-medium text-gray-700 mb-1">Filter by Raw Log:</label>
                                        <input type="text" id="validatorRawFilterInput" class="w-full h-9 px-3 border rounded-md shadow-sm text-xs" placeholder="Search raw log...">
                                    </div>
                                </div>
                                <div class="flex items-center gap-3 pt-1">
                                    <button id="startValidationBtn" class="bg-indigo-600 hover:bg-indigo-700 text-white font-semibold text-xs px-4 rounded-lg h-9">Start Checking</button>
                                    <button id="clearValidatorFilterBtn" class="bg-gray-200 hover:bg-gray-300 text-gray-800 font-medium text-xs px-4 rounded-lg h-9">Clear Filter</button>
                                    <div class="flex items-center gap-3 text-[11px] text-gray-700 ml-1">
                                        <label class="inline-flex items-center gap-1.5"><input type="radio" name="validatorSourceFilter" value="all" checked> <span>All</span></label>
                                        <label class="inline-flex items-center gap-1.5" data-ios-hidden-source="appmetrica"><input type="radio" name="validatorSourceFilter" value="appmetrica"> <span>Appmetrica</span></label>
                                        <label class="inline-flex items-center gap-1.5"><input type="radio" name="validatorSourceFilter" value="firebase"> <span>Firebase</span></label>
                                    </div>
                                </div>
                            </div>
                        </div>
                        <div class="lg:col-span-2">
                            <div class="text-xs font-semibold text-gray-700 mb-2">Default Events Status</div>
                            <div id="defaultEventStatusList" class="flex flex-wrap gap-1.5 text-xs"></div>
                        </div>
                    </div>
                </div>
                <div class="bg-white rounded-xl shadow-md p-4">
                    <div class="overflow-x-auto">
                        <table class="min-w-full bg-white">
                           <thead class="bg-gray-50 sticky top-0 z-10">
                                <tr>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Device</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Status</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Event Name</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Details</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Raw Log</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Action</th>
                                </tr>
                            </thead>
                            <tbody id="validatorTableBody" class="divide-y divide-gray-200"></tbody>
                        </table>
                    </div>
                </div>
            </div>

            <!-- TAB 3A: Default Ad Events -->
            <div id="tabContentDefaultAdEvents" class="hidden">
                <div class="bg-white rounded-xl shadow-md p-4 mb-4">
                    <div class="flex flex-wrap items-center gap-3">
                        <label for="defaultAdEventProfileSelect" class="text-xs font-medium text-gray-700">Default File:</label>
                        <select id="defaultAdEventProfileSelect" class="h-9 min-w-[260px] px-3 border rounded-md shadow-sm text-xs"></select>
                        <span id="defaultAdEventProfileGameText" class="text-xs font-medium text-indigo-700"></span>
                        <span class="text-xs text-gray-500">✓ = khớp ad_platform + ad_format; các bảng platform riêng khớp ad_platform; ô trống = chưa thấy log</span>
                    </div>
                </div>
                <div id="defaultAdEventMatrix" class="space-y-4"></div>
            </div>

            <!-- TAB 3A: BrightSDK -->
            <div id="tabContentBrightSDK" class="hidden">
                <div id="brightSkadCard" class="bg-white rounded-xl shadow-md p-4">
                    <div id="brightSkadLayout" class="gap-3">
                        <div class="flex flex-wrap items-center gap-2 bg-indigo-50 p-2.5 rounded-lg border border-indigo-100">
                            <label for="brightSkadPresetSelect" class="text-sm font-semibold text-gray-700 whitespace-nowrap">Bright/SKAds preset:</label>
                            <select id="brightSkadPresetSelect" class="h-9 min-w-[220px] px-3 border rounded-md shadow-sm text-xs bg-white">
                                <option value="">Loading presets...</option>
                            </select>
                            <button id="reloadBrightSkadPresetsBtn" type="button" class="h-9 shrink-0 rounded border border-indigo-200 bg-white px-3 text-xs font-semibold text-indigo-700 hover:bg-indigo-100">Reload</button>
                            <span id="brightSkadPresetStatus" class="text-xs text-slate-500">C-192-iOS sẽ được chọn mặc định.</span>
                        </div>
                        <div class="flex flex-wrap items-center gap-2 bg-gray-50 p-2.5 rounded-lg border">
                            <span class="text-sm font-semibold text-gray-700 whitespace-nowrap">Upload IPA:</span>
                            <input type="file" id="brightSdkFileInput" accept=".ipa" class="hidden">
                            <button id="importBrightSdkBtn" class="bg-indigo-600 hover:bg-indigo-700 text-white font-semibold py-2 px-3 rounded shadow text-xs">Choose IPA</button>
                            <button id="clearBrightSdkBtn" class="bg-slate-200 hover:bg-slate-300 text-gray-800 font-semibold py-2 px-3 rounded shadow text-xs">Clear</button>
                            <div class="flex flex-wrap items-center gap-x-6 gap-y-1 ml-4 text-sm text-slate-600">
                                <div>
                                    <span class="font-semibold">App Name:</span>
                                    <span id="brightSdkAppNameValue" class="font-mono text-slate-800 ml-1">Not Found</span>
                                </div>
                                <div>
                                    <span class="font-semibold">BrightSDK version:</span>
                                    <span id="brightSdkVersionValue" class="font-mono text-slate-800 ml-1">Not Found</span>
                                </div>
                            </div>
                        </div>
                        <div id="brightSkadCompare" class="bg-white rounded-lg border border-slate-200 overflow-hidden">
                            <div class="flex flex-wrap items-center justify-between gap-2 bg-slate-50 px-3 py-2 border-b">
                                <div class="flex flex-wrap items-center gap-x-4 gap-y-1">
                                    <div class="font-semibold text-sm text-slate-700">Bright/SKAds comparison</div>
                                    <label class="flex items-center gap-1.5 text-xs text-slate-700 cursor-pointer select-none">
                                        <input id="brightSkadNotPassedOnly" type="checkbox">
                                        Show only not PASSED (STRANGE / MISSING / FAILED)
                                    </label>
                                </div>
                                <div id="brightSkadCompareSummary" class="text-xs text-slate-500">Upload IPA để bắt đầu compare.</div>
                            </div>
                            <div id="brightSkadExtraWarning" class="hidden px-3 py-2 text-xs text-amber-800 bg-amber-50 border-b border-amber-200"></div>
                            <div id="brightSkadCompareScroll">
                                <table class="min-w-full text-xs">
                                    <thead class="bg-gray-50 sticky top-0 z-10">
                                        <tr>
                                            <th class="text-center font-semibold text-gray-600 py-2 px-3 border-b">Status</th>
                                            <th class="text-left font-semibold text-gray-600 py-2 px-3 border-b">Item</th>
                                            <th class="text-left font-semibold text-gray-600 py-2 px-3 border-b">Actual</th>
                                            <th class="text-left font-semibold text-gray-600 py-2 px-3 border-b">Expected</th>
                                        </tr>
                                    </thead>
                                    <tbody id="brightSkadCompareBody">
                                        <tr><td colspan="4" class="py-3 px-3 text-center text-slate-500 italic">Chưa có IPA để compare.</td></tr>
                                    </tbody>
                                </table>
                            </div>
                        </div>
                    </div>
                </div>
            </div>

            <!-- TAB 4: Specific -->
            <div id="tabContentSpecific" class="hidden">
                <div class="bg-white rounded-xl shadow-md p-4 mb-4">
                    <div class="grid grid-cols-1 lg:grid-cols-[minmax(0,1fr)_150px_minmax(0,1fr)] gap-4 items-start">
                         <div>
                            <label for="specificEventInput" class="block text-xs font-medium text-gray-700 mb-1">Filter by Event Names:</label>
                            <textarea id="specificEventInput" class="w-full h-[4.25rem] resize-none p-2 border rounded-md shadow-sm" placeholder="Leave empty to show all events..."></textarea>
                         </div>
                         <div>
                            <label class="block text-xs font-medium text-gray-700 mb-1">Source Filter:</label>
                            <div class="flex flex-col gap-2 text-xs text-gray-700 pt-1">
                                <label class="inline-flex items-center gap-1.5">
                                    <input type="radio" name="specificSourceFilter" value="all" checked>
                                    <span>All</span>
                                </label>
                                <label class="inline-flex items-center gap-1.5">
                                    <input type="radio" name="specificSourceFilter" value="firebase">
                                    <span>Firebase</span>
                                </label>
                                <label class="inline-flex items-center gap-1.5">
                                    <input type="radio" name="specificSourceFilter" value="appmetrica">
                                    <span>Appmetrica</span>
                                </label>
                            </div>
                         </div>
                         <div>
                            <label for="specificParamInput" class="block text-xs font-medium text-gray-700 mb-1">Filter by Text:</label>
                            <textarea id="specificParamInput" class="w-full h-[4.25rem] resize-none p-2 border rounded-md shadow-sm" placeholder="Leave empty to show all raw logs..."></textarea>
                         </div>
                    </div>
                </div>
                <div class="bg-white rounded-xl shadow-md p-4">
                    <div class="overflow-x-auto">
                        <table class="min-w-full bg-white">
                           <thead class="bg-gray-50 sticky top-0 z-10">
                                <tr>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Device</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Status</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Event Name</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Details</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Raw Log</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Action</th>
                                </tr>
                            </thead>
                            <tbody id="specificEventTableBody" class="divide-y divide-gray-200"></tbody>
                        </table>
                    </div>
                </div>
            </div>

            <!-- TAB 5: Revenue -->
            <div id="tabContentAdRevenue" class="hidden">
                <div class="bg-white rounded-xl shadow-md p-4 mb-4">
                     <div class="grid grid-cols-1 md:grid-cols-[minmax(260px,380px)_minmax(0,1fr)] gap-4 items-start">
                        <div class="space-y-3">
                            <div class="flex items-center gap-3">
                                <label for="adRevenueProfileSelect" class="text-xs font-medium text-gray-700 whitespace-nowrap">Game Profile:</label>
                                <p id="adRevenueProfileGameText" class="text-xs font-medium text-indigo-700"></p>
                            </div>
                            <select id="adRevenueProfileSelect" class="w-full h-10 px-3 border rounded-md shadow-sm text-sm"></select>
                        </div>
                        <div class="space-y-3">
                            <div>
                                <label class="block text-xs font-medium text-gray-700 mb-1">Source Filter:</label>
                                <div class="flex flex-wrap items-center gap-x-4 gap-y-2 text-sm">
                                    <label class="inline-flex items-center whitespace-nowrap">
                                        <input name="adRevenueSourceFilter" type="radio" value="all" checked class="h-4 w-4 text-indigo-600 border-gray-300 focus:ring-indigo-500">
                                        <span class="ml-2 text-sm text-gray-900">All</span>
                                    </label>
                                    <label class="inline-flex items-center whitespace-nowrap">
                                        <input name="adRevenueSourceFilter" type="radio" value="appmetrica" class="h-4 w-4 text-indigo-600 border-gray-300 focus:ring-indigo-500">
                                        <span class="ml-2 text-sm text-gray-900">Appmetrica</span>
                                    </label>
                                    <label class="inline-flex items-center whitespace-nowrap">
                                        <input name="adRevenueSourceFilter" type="radio" value="appsflyer" class="h-4 w-4 text-indigo-600 border-gray-300 focus:ring-indigo-500">
                                        <span class="ml-2 text-sm text-gray-900">Appsflyer</span>
                                    </label>
                                    <label class="inline-flex items-center whitespace-nowrap">
                                        <input name="adRevenueSourceFilter" type="radio" value="adjust" class="h-4 w-4 text-indigo-600 border-gray-300 focus:ring-indigo-500">
                                        <span class="ml-2 text-sm text-gray-900">Adjust</span>
                                    </label>
                                </div>
                            </div>
                            <div>
                                <label for="adRevenueFilterInput" class="block text-xs font-medium text-gray-700 mb-1">Filter logs by text:</label>
                                <input type="text" id="adRevenueFilterInput" class="w-full p-2 border rounded-md shadow-sm" placeholder="Search in raw log...">
                            </div>
                        </div>
                    </div>
                </div>
                <div class="bg-white rounded-xl shadow-md p-4">
                    <div class="overflow-x-auto">
                        <table class="min-w-full bg-white">
                           <thead class="bg-gray-50 sticky top-0 z-10">
                                <tr>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Device</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Status</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Event Name</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Details</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Raw Log</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Action</th>
                                </tr>
                            </thead>
                            <tbody id="adRevenueTableBody" class="divide-y divide-gray-200"></tbody>
                        </table>
                    </div>
                </div>
            </div>

            <!-- TAB 6: CallbackAd -->
            <div id="tabContentCallbackAd" class="hidden">
                 <div class="bg-white rounded-xl shadow-md p-4">
                    <div class="mb-3 grid grid-cols-1 lg:grid-cols-[1fr_minmax(320px,420px)] gap-4 items-end">
                        <div>
                            <label class="block text-xs font-medium text-gray-700">Filter by Type:</label>
                            <div class="mt-2 flex flex-wrap lg:flex-nowrap items-center gap-x-4 gap-y-2 text-sm">
                                <label class="inline-flex items-center whitespace-nowrap">
                                    <input id="callbackTypeAll" name="callbackType" type="checkbox" value="all" checked class="h-4 w-4 text-indigo-600 border-gray-300 rounded focus:ring-indigo-500">
                                    <span class="ml-2 text-sm text-gray-900">All</span>
                                </label>
                                <label class="inline-flex items-center whitespace-nowrap">
                                    <input id="callbackTypeCallback" name="callbackType" type="checkbox" value="callback" class="h-4 w-4 text-indigo-600 border-gray-300 rounded focus:ring-indigo-500">
                                    <span class="ml-2 text-sm text-gray-900">Callback Levelplay</span>
                                </label>
                                <label class="inline-flex items-center whitespace-nowrap">
                                    <input id="callbackTypeMax" name="callbackType" type="checkbox" value="max_callback" class="h-4 w-4 text-indigo-600 border-gray-300 rounded focus:ring-indigo-500">
                                    <span class="ml-2 text-sm text-gray-900">Callback Max</span>
                                </label>
                                <label class="inline-flex items-center whitespace-nowrap">
                                    <input id="callbackTypeGadsme" name="callbackType" type="checkbox" value="gadsme_callback" class="h-4 w-4 text-indigo-600 border-gray-300 rounded focus:ring-indigo-500">
                                    <span class="ml-2 text-sm text-gray-900">Callback Gadsme</span>
                                </label>
                                <label class="inline-flex items-center whitespace-nowrap">
                                    <input id="callbackTypeAdverty5" name="callbackType" type="checkbox" value="adverty5_callback" class="h-4 w-4 text-indigo-600 border-gray-300 rounded focus:ring-indigo-500">
                                    <span class="ml-2 text-sm text-gray-900">Callback Adverty5</span>
                                </label>
                                <label class="inline-flex items-center whitespace-nowrap">
                                    <input id="callbackTypeAdEvent" name="callbackType" type="checkbox" value="ad_event" class="h-4 w-4 text-indigo-600 border-gray-300 rounded focus:ring-indigo-500">
                                    <span class="ml-2 text-sm text-gray-900">Ad Event</span>
                                </label>
                            </div>
                        </div>
                        <div class="lg:justify-self-end w-full lg:max-w-[420px]">
                            <label for="callbackAdFilterInput" class="block text-xs font-medium text-gray-700">Filter (in raw log):</label>
                            <input type="text" id="callbackAdFilterInput" class="mt-1 block w-full p-2 border border-gray-300 rounded-md shadow-sm focus:ring-indigo-500 focus:border-indigo-500" placeholder="Search...">
                        </div>
                    </div>
                    <div class="overflow-x-auto">
                        <table class="min-w-full bg-white">
                            <thead class="bg-gray-50 sticky top-0 z-10">
                                <tr>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Device</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Type</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Event / Key</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Details</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Raw Log</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Action</th>
                                </tr>
                            </thead>
                            <tbody id="callbackAdTableBody" class="divide-y divide-gray-200"></tbody>
                        </table>
                    </div>
                </div>
            </div>

            <!-- TAB 7: Bidding -->
            <div id="tabContentPriceRotation" class="hidden">
                <div class="bg-white rounded-xl shadow-md p-4">
                    <div class="mb-3 grid grid-cols-1 lg:grid-cols-[1fr_minmax(320px,520px)] gap-4 items-end">
                        <div>
                            <label class="block text-xs font-medium text-gray-700">Filter by Type:</label>
                            <div class="mt-2 flex flex-wrap items-center gap-x-4 gap-y-2 text-sm">
                                <label class="inline-flex items-center whitespace-nowrap">
                                    <input id="priceRotationTypeAll" name="priceRotationTypeFilter" type="checkbox" value="all" checked class="h-4 w-4 text-indigo-600 border-gray-300 rounded focus:ring-indigo-500">
                                    <span class="ml-2 text-sm text-gray-900">All</span>
                                </label>
                                <label class="inline-flex items-center whitespace-nowrap">
                                    <input id="priceRotationTypeLevelPlay" name="priceRotationTypeFilter" type="checkbox" value="levelplay" class="h-4 w-4 text-indigo-600 border-gray-300 rounded focus:ring-indigo-500">
                                    <span class="ml-2 text-sm text-gray-900">LevelPlay</span>
                                </label>
                                <label class="inline-flex items-center whitespace-nowrap">
                                    <input id="priceRotationTypeMax" name="priceRotationTypeFilter" type="checkbox" value="max" class="h-4 w-4 text-indigo-600 border-gray-300 rounded focus:ring-indigo-500">
                                    <span class="ml-2 text-sm text-gray-900">MAX</span>
                                </label>
                                <label class="inline-flex items-center whitespace-nowrap">
                                    <input id="priceRotationTypePriceCompare" name="priceRotationTypeFilter" type="checkbox" value="pricecompare" class="h-4 w-4 text-indigo-600 border-gray-300 rounded focus:ring-indigo-500">
                                    <span class="ml-2 text-sm text-gray-900">PriceCompare</span>
                                </label>
                                <label class="inline-flex items-center whitespace-nowrap">
                                    <input id="priceRotationTypeWaterfall" name="priceRotationTypeFilter" type="checkbox" value="waterfall" class="h-4 w-4 text-indigo-600 border-gray-300 rounded focus:ring-indigo-500">
                                    <span class="ml-2 text-sm text-gray-900">Waterfall</span>
                                </label>
                                <label class="inline-flex items-center whitespace-nowrap">
                                    <input id="priceRotationTypeRewardedCap" name="priceRotationTypeFilter" type="checkbox" value="rewardedcap" class="h-4 w-4 text-indigo-600 border-gray-300 rounded focus:ring-indigo-500">
                                    <span class="ml-2 text-sm text-gray-900">RewardedCap</span>
                                </label>
                                <label class="inline-flex items-center whitespace-nowrap">
                                    <input id="priceRotationTypeInterstitialCap" name="priceRotationTypeFilter" type="checkbox" value="interstitialcap" class="h-4 w-4 text-indigo-600 border-gray-300 rounded focus:ring-indigo-500">
                                    <span class="ml-2 text-sm text-gray-900">InterstitialCap</span>
                                </label>
                            </div>
                            <label class="block text-xs font-medium text-gray-700 mt-3">Filter by Ad Type:</label>
                            <div class="mt-2 flex flex-wrap items-center gap-x-4 gap-y-2 text-sm">
                                <label class="inline-flex items-center whitespace-nowrap">
                                    <input id="priceRotationAdTypeAll" name="priceRotationAdTypeFilter" type="checkbox" value="all" checked class="h-4 w-4 text-indigo-600 border-gray-300 rounded focus:ring-indigo-500">
                                    <span class="ml-2 text-sm text-gray-900">All</span>
                                </label>
                                <label class="inline-flex items-center whitespace-nowrap">
                                    <input id="priceRotationAdTypeRewarded" name="priceRotationAdTypeFilter" type="checkbox" value="rewarded" class="h-4 w-4 text-indigo-600 border-gray-300 rounded focus:ring-indigo-500">
                                    <span class="ml-2 text-sm text-gray-900">Rewarded</span>
                                </label>
                                <label class="inline-flex items-center whitespace-nowrap">
                                    <input id="priceRotationAdTypeInterstitial" name="priceRotationAdTypeFilter" type="checkbox" value="interstitial" class="h-4 w-4 text-indigo-600 border-gray-300 rounded focus:ring-indigo-500">
                                    <span class="ml-2 text-sm text-gray-900">Interstitial</span>
                                </label>
                                <label class="inline-flex items-center whitespace-nowrap">
                                    <input id="priceRotationAdTypeBanner" name="priceRotationAdTypeFilter" type="checkbox" value="banner" class="h-4 w-4 text-indigo-600 border-gray-300 rounded focus:ring-indigo-500">
                                    <span class="ml-2 text-sm text-gray-900">Banner</span>
                                </label>
                                <label class="inline-flex items-center whitespace-nowrap">
                                    <input id="priceRotationAdTypeMREC" name="priceRotationAdTypeFilter" type="checkbox" value="mrec" class="h-4 w-4 text-indigo-600 border-gray-300 rounded focus:ring-indigo-500">
                                    <span class="ml-2 text-sm text-gray-900">MREC</span>
                                </label>
                            </div>
                        </div>
                        <div class="lg:justify-self-end w-full lg:max-w-[520px]">
                            <label for="priceRotationFilterInput" class="block text-xs font-medium text-gray-700">Filter (in raw log):</label>
                            <input type="text" id="priceRotationFilterInput" class="mt-1 block w-full p-2 border border-gray-300 rounded-md shadow-sm focus:ring-indigo-500 focus:border-indigo-500" placeholder="Search...">
                        </div>
                    </div>
                    <div class="overflow-x-auto">
                        <table class="w-full min-w-[1100px] table-fixed bg-white">
                            <colgroup>
                                <col style="width: 13%;">
                                <col style="width: 14%;">
                                <col style="width: 29%;">
                                <col style="width: 36%;">
                                <col style="width: 8%;">
                            </colgroup>
                            <thead class="bg-gray-50 sticky top-0 z-10">
                                <tr>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Device</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Type</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Details</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Raw Log</th>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Action</th>
                                </tr>
                            </thead>
                            <tbody id="priceRotationTableBody" class="divide-y divide-gray-200"></tbody>
                        </table>
                    </div>
                </div>
            </div>

            <!-- TAB 8: SDK Check -->
            <div id="tabContentSdkCheck" class="hidden">
                <div class="bg-white rounded-xl shadow-md p-4 mb-4">
                    <h2 class="text-lg font-semibold mb-2">SDK Check Setup</h2>
                    <div class="grid grid-cols-1 md:grid-cols-[minmax(0,4fr)_minmax(280px,5fr)] gap-4 items-end">
                         <div>
                            <label for="sdkCheckInput" class="block text-xs font-medium text-gray-700 mb-1">SDKs to Check (manual input):</label>
                            <textarea id="sdkCheckInput" rows="8" class="w-full p-2 border rounded-md shadow-sm font-mono text-sm" placeholder="Chọn Saved SDK List hoặc nhập danh sách thủ công..."></textarea>
                         </div>
                         <div class="flex flex-col gap-3">
                            <div id="sdkCheckPresetPanel" class="rounded-lg border border-indigo-100 bg-indigo-50 p-3">
                                <div class="mb-2 flex items-center justify-between gap-2">
                                    <label class="block text-xs font-semibold text-indigo-900">Saved SDK List</label>
                                    <button id="reloadSdkCheckPresetsBtn" type="button" class="shrink-0 rounded border border-indigo-200 bg-white px-2 py-1 text-[11px] font-semibold text-indigo-700 hover:bg-indigo-100">Reload</button>
                                </div>
                                <div id="sdkCheckPresetList" class="flex flex-wrap gap-2"></div>
                                <div id="sdkCheckPresetStatus" class="mt-2 text-[11px] text-slate-600">Chọn preset để tự nạp danh sách.</div>
                            </div>
                            <button id="startSdkCheckBtn" class="bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-semibold py-2 px-4 rounded-lg w-full h-10">Start Checking</button>
                         </div>
                    </div>
                </div>
                <div class="bg-white rounded-xl shadow-md p-4">
                    <div class="flex items-center justify-between gap-3 mb-2">
                        <h2 class="text-lg font-semibold">SDK Check Results</h2>
                        <span id="sdkCheckPlatformBadge" class="text-xs font-semibold bg-slate-100 text-slate-700 px-3 py-1 rounded-full">Android Table</span>
                    </div>
                    <div id="sdkCheckAndroidPanel" class="sdk-check-panel overflow-x-auto" data-sdk-platform="android">
                        <div class="text-xs font-semibold text-slate-500 mb-2">Android SDK Check</div>
                        <table class="min-w-full bg-white">
                            <tbody id="sdkCheckTableBody" class="divide-y divide-gray-200"></tbody>
                        </table>
                    </div>
                    <div id="sdkCheckIosPanel" class="sdk-check-panel overflow-x-auto hidden" data-sdk-platform="ios">
                        <div class="text-xs font-semibold text-slate-500 mb-2">iOS SDK Check</div>
                        <table class="min-w-full bg-white">
                            <tbody id="sdkCheckIosTableBody" class="divide-y divide-gray-200">
                                <tr><td class="py-2 px-4 text-sm text-gray-500 italic">iOS table ready. Device connection will be added in the next step.</td></tr>
                            </tbody>
                        </table>
                    </div>
                </div>
            </div>

            <!-- TAB 8A: Services Checker -->
            <div id="tabContentServicesChecker" class="hidden">
                <div class="bg-white rounded-xl shadow-md p-4">
                    <div class="flex items-center justify-between gap-3 mb-3">
                        <span id="servicesCheckerStatus" class="text-sm text-slate-500" role="status">Ready to start.</span>
                    </div>
                    <div id="servicesCheckerError" class="hidden mb-3 rounded-lg border border-red-200 bg-red-50 px-3 py-2 text-sm text-red-700" role="alert"></div>
                    <iframe id="servicesCheckerFrame" title="Services Checker" class="hidden w-full rounded-lg border border-slate-200 bg-white" style="height: 78vh; min-height: 620px;"></iframe>
                </div>
            </div>
            
            <!-- TAB: Performance -->
            <div id="tabContentPerformance" class="hidden">
                <div class="bg-white rounded-xl shadow-md p-4 flex flex-col gap-3">
                    <div class="flex flex-wrap items-center gap-2 bg-gray-50 p-2.5 rounded-lg border">
                        <span class="text-sm font-semibold text-gray-700 inline-flex items-center" data-perf-help="device">Device:</span>
                        <select id="perfDeviceSelect" class="py-1.5 px-2 text-xs border rounded-md shadow-sm min-w-[220px] bg-white"></select>
                        <span id="perfPackageLabel" class="text-sm font-semibold text-gray-700 ml-2 inline-flex items-center" data-perf-help="package">Package:</span>
                        <input type="text" id="perfPackageInput" placeholder="com.example.game" class="border py-1.5 px-2 rounded text-xs w-56 outline-none">
                        <select id="perfPresetSelect" class="py-1.5 px-2 text-xs border rounded-md shadow-sm bg-white max-w-[200px]" data-perf-help="preset" aria-label="Quick select a project"><option value="">Quick select…</option></select>
                        <button id="perfForegroundBtn" type="button" class="bg-white hover:bg-slate-100 border border-slate-300 text-slate-700 font-semibold py-1.5 px-3 rounded text-xs" data-perf-help="foreground">Use open app</button>
                        <button id="perfStartBtn" type="button" data-perf-help="start" class="bg-indigo-600 hover:bg-indigo-700 text-white font-semibold py-1.5 px-4 rounded shadow text-xs">Start</button>
                        <label class="flex items-center gap-1.5 ml-2 text-xs text-gray-700" data-perf-help="capture">
                            <input type="checkbox" id="perfCaptureToggle" class="h-3.5 w-3.5">
                            <span class="font-semibold">Capture when FPS ≤</span>
                            <input type="number" id="perfCaptureThreshold" value="40" min="1" max="240" class="border py-1 px-1.5 rounded text-xs w-14 outline-none">
                        </label>
                        <button id="perfOpenCapturesBtn" type="button" data-perf-help="open_captures" class="bg-white hover:bg-slate-100 border border-slate-300 text-slate-700 font-semibold py-1.5 px-3 rounded text-xs">Open captures <span id="perfCaptureCount" class="text-gray-500"></span></button>
                        <button id="perfClearCapturesBtn" type="button" data-perf-help="clear_captures" class="bg-white hover:bg-red-50 border border-red-300 text-red-600 font-semibold py-1.5 px-3 rounded text-xs disabled:opacity-50 disabled:cursor-not-allowed">Clear captures</button>
                        <button id="perfSessionsBtn" type="button" data-perf-help="sessions" class="bg-slate-600 hover:bg-slate-700 text-white font-semibold py-1.5 px-3 rounded text-xs">Recorded sessions</button>
                        <span id="perfStatus" class="text-xs text-gray-500 ml-1" role="status">Connect an Android or iOS device by USB, open the game, then Start.</span>
                    </div>
                    <div id="perfIosToolBanner" class="hidden flex flex-col gap-1.5 bg-amber-50 border border-amber-300 text-amber-900 rounded-lg px-3 py-2 text-xs">
                        <div class="font-semibold" id="perfIosToolTitle">Máy tính này chưa có pymobiledevice3 nên chưa đo được iPhone.</div>
                        <div id="perfIosToolSteps"></div>
                        <div id="perfIosToolCommands" class="flex flex-col gap-1"></div>
                        <div class="flex flex-wrap items-center gap-2">
                            <button id="perfIosToolRecheck" type="button" class="bg-amber-500 hover:bg-amber-600 text-white font-semibold py-1 px-2.5 rounded">Check again</button>
                            <span id="perfIosToolInfo" class="text-amber-800"></span>
                        </div>
                    </div>
                    <div id="perfViewBanner" class="hidden flex flex-wrap items-center gap-2 bg-amber-50 border border-amber-300 text-amber-900 rounded-lg px-3 py-2 text-xs">
                        <span class="font-semibold">Viewing a saved session:</span>
                        <span id="perfViewInfo"></span>
                        <button id="perfViewBackBtn" type="button" class="ml-auto bg-white hover:bg-amber-100 border border-amber-400 text-amber-900 font-semibold py-1 px-3 rounded">Back to live</button>
                    </div>
                    <div id="perfTiles" class="grid grid-cols-2 sm:grid-cols-4 xl:grid-cols-7 gap-2">
                        <div class="perf-tile" data-perf-help="fps_now"><div class="perf-tile-label flex items-center">FPS now</div><div id="perfTileFps" class="perf-tile-value">–</div></div>
                        <div class="perf-tile" data-perf-help="fps_avg"><div class="perf-tile-label flex items-center">Avg FPS</div><div id="perfTileAvg" class="perf-tile-value">–</div></div>
                        <div class="perf-tile" data-perf-help="fps_low"><div class="perf-tile-label flex items-center">Low FPS (5%)</div><div id="perfTileLow" class="perf-tile-value">–</div></div>
                        <div class="perf-tile" data-perf-help="jank"><div class="perf-tile-label flex items-center">Jank frames</div><div id="perfTileJank" class="perf-tile-value">–</div></div>
                        <div class="perf-tile" data-perf-help="mem_now"><div class="perf-tile-label flex items-center"><span id="perfMemNowLabel">Memory now (PSS)</span></div><div id="perfTileMem" class="perf-tile-value">–</div></div>
                        <div class="perf-tile" data-perf-help="mem_peak"><div class="perf-tile-label flex items-center"><span id="perfMemPeakLabel">Peak memory (PSS)</span></div><div id="perfTileMemPeak" class="perf-tile-value">–</div></div>
                        <div class="perf-tile" data-perf-help="duration"><div class="perf-tile-label flex items-center">Duration</div><div id="perfTileTime" class="perf-tile-value">–</div></div>
                    </div>
                    <div class="border rounded-lg p-3">
                        <div class="flex items-center justify-between mb-1">
                            <h3 class="text-sm font-semibold text-gray-700 flex items-center" data-perf-help="fps_chart">FPS</h3>
                            <span id="perfRefreshInfo" class="text-xs text-gray-500"></span>
                        </div>
                        <div class="perf-chart-wrap"><canvas id="perfFpsChart" class="perf-chart" style="height: 240px;" aria-label="FPS over time"></canvas><div class="perf-tooltip hidden"></div></div>
                    </div>
                    <div class="border rounded-lg p-3">
                        <div class="flex items-center justify-between mb-1 flex-wrap gap-2">
                            <h3 class="text-sm font-semibold text-gray-700 flex items-center gap-1" data-perf-help="mem_chart">Memory (MB) <span id="perfMemNote" class="font-normal text-gray-500">· RSS every 1 s, PSS detail every 10 s</span></h3>
                            <div id="perfMemLegend" class="flex items-center gap-3 text-xs text-gray-600"></div>
                        </div>
                        <div class="perf-chart-wrap"><canvas id="perfMemChart" class="perf-chart" style="height: 260px;" aria-label="Memory over time"></canvas><div class="perf-tooltip hidden"></div></div>
                    </div>
                </div>
            </div>

            <div id="perfIosToolToast" class="hidden fixed bottom-4 right-4 z-[65] max-w-sm bg-white border border-amber-300 shadow-lg rounded-lg p-3 text-xs text-gray-800">
                <div class="font-semibold text-amber-800 mb-1">Thiếu pymobiledevice3 trên máy này</div>
                <div class="mb-2">Tab Performance cần nó để đo FPS/RAM trên iPhone (Android không cần). Cài một lần là dùng được.</div>
                <div class="flex gap-2 justify-end">
                    <button id="perfIosToastHide" type="button" class="text-gray-500 hover:text-gray-800 font-semibold py-1 px-2">Không nhắc lại</button>
                    <button id="perfIosToastShow" type="button" class="bg-amber-500 hover:bg-amber-600 text-white font-semibold py-1 px-2.5 rounded">Xem cách cài</button>
                </div>
            </div>

            <div id="perfSessionsModal" class="fixed inset-0 z-50 flex items-center justify-center bg-black bg-opacity-50 hidden">
                <div class="bg-white rounded-xl shadow-lg p-4 w-[min(1100px,96vw)] max-h-[90vh] flex flex-col">
                    <div class="flex items-center gap-3 border-b pb-3 mb-3 flex-wrap">
                        <h2 class="text-lg font-bold text-gray-800">Recorded performance sessions</h2>
                        <input type="text" id="perfSessionsFilter" placeholder="Filter by project or device" class="border py-1.5 px-2 rounded text-xs w-56 outline-none">
                        <span id="perfSessionsInfo" class="text-xs text-gray-500"></span>
                        <button id="perfSessionsClose" type="button" class="ml-auto text-gray-500 hover:text-gray-800 text-2xl font-bold leading-none" aria-label="Close">&times;</button>
                    </div>
                    <div class="overflow-auto">
                        <table class="w-full text-xs">
                            <thead class="text-left text-gray-500 border-b sticky top-0 bg-white">
                                <tr><th class="py-1.5 pr-3">Started</th><th class="pr-3">Project</th><th class="pr-3">Device</th><th class="pr-3">Duration</th><th class="pr-3 text-right">Avg FPS</th><th class="pr-3 text-right">Low FPS</th><th class="pr-3 text-right">Jank</th><th class="pr-3 text-right">Peak memory</th><th class="pr-3 text-right">Shots</th><th></th></tr>
                            </thead>
                            <tbody id="perfSessionsRows"></tbody>
                        </table>
                    </div>
                </div>
            </div>

            <!-- TAB: Default Config (RemoteConfig defaults in the game log vs the config sheet) -->
            <div id="tabContentDefaultConfig" class="hidden">
                <div class="bg-white rounded-xl shadow-md p-4 mb-4">
                    <div class="flex items-center justify-between gap-3 flex-wrap mb-2">
                        <h2 class="text-lg font-semibold">Default Config</h2>
                        <div class="flex items-center gap-2 text-sm">
                            <span class="text-gray-600">Platform:</span>
                            <span id="configCheckPlatformLabel" class="font-semibold" title="The Platform selected in EventInspector">Android</span>
                            <button type="button" id="configCheckResetBtn" class="text-xs font-semibold py-1.5 px-3 rounded-md border border-slate-300 bg-white text-slate-700 hover:bg-slate-100">Reset</button>
                        </div>
                    </div>
                    <p class="text-xs text-gray-500 mb-3">Compares the Firebase RemoteConfig default values printed by the game
                        (<code>[[Firebase,RemoteConfig]] ...->_LogConfigs</code>) with the config sheet. The sheet download
                        (id, android, ios) is read from the column of the selected Platform; an empty iOS cell uses the Android value.</p>
                    <form id="configCheckForm">
                        <div class="grid grid-cols-1 md:grid-cols-2 gap-4 mb-3">
                            <div>
                                <label for="configCheckLogFile" class="block text-xs font-medium text-gray-700 mb-1">Game log (.log Package Log export, prefer the _full.log):</label>
                                <input type="file" name="log_file" id="configCheckLogFile" accept=".log" data-config-check-ext=".log" class="block w-full text-sm" required>
                            </div>
                            <div>
                                <label for="configCheckSheetFile" class="block text-xs font-medium text-gray-700 mb-1">Config sheet (.csv download of the sheet):</label>
                                <input type="file" name="sheet_file" id="configCheckSheetFile" accept=".csv" data-config-check-ext=".csv" class="block w-full text-sm">
                            </div>
                        </div>
                        <label for="configCheckSheetText" class="block text-xs font-medium text-gray-700 mb-1">Or paste the sheet (copied cells: name, value):</label>
                        <textarea name="sheet_text" id="configCheckSheetText" rows="3" class="w-full p-2 border rounded-md shadow-sm font-mono text-sm mb-3" placeholder="Used when no sheet file is selected"></textarea>
                        <div class="flex items-center gap-3">
                            <button type="submit" id="configCheckRunBtn" class="bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-semibold py-2 px-4 rounded-md">Check configs</button>
                            <span id="configCheckStatus" class="text-sm text-gray-600"></span>
                        </div>
                    </form>
                </div>
                <div id="configCheckResults" class="bg-white rounded-xl shadow-md p-4 hidden">
                    <div class="flex items-center justify-between gap-3 flex-wrap mb-3">
                        <div id="configCheckSummary" class="text-sm"></div>
                        <div class="flex items-center gap-2">
                            <select id="configCheckFilter" class="border border-gray-300 rounded-md px-2 py-1.5 text-sm bg-white">
                                <option value="">All statuses</option>
                                <option value="problems">Problems only (DIFF / SHEET_JSON_INVALID / MISSING / EXTRA)</option>
                                <option value="MATCH">MATCH</option>
                                <option value="MATCH_SPLIT_ARTIFACT">MATCH_SPLIT_ARTIFACT</option>
                                <option value="PARTIAL_MATCH">PARTIAL_MATCH (log iOS bị cắt)</option>
                                <option value="DIFF">DIFF</option>
                                <option value="SHEET_JSON_INVALID">SHEET_JSON_INVALID</option>
                                <option value="MISSING_IN_BUILD">MISSING_IN_BUILD</option>
                                <option value="EXTRA_IN_BUILD">EXTRA_IN_BUILD</option>
                            </select>
                            <button type="button" id="configCheckExportBtn" class="text-xs font-semibold py-1.5 px-3 rounded-md border border-slate-300 bg-white text-slate-700 hover:bg-slate-100">Export CSV</button>
                        </div>
                    </div>
                    <div id="configCheckOutput" class="overflow-x-auto"></div>
                </div>
            </div>

            <!-- TAB 8: Package -->
            <div id="tabContentPackage" class="hidden">
                 <div class="bg-white rounded-xl shadow-md p-5 mb-4">
                     <div class="grid grid-cols-1 lg:grid-cols-[0.85fr_1.7fr] gap-6 items-start">
                        <div class="max-w-md">
                            <label for="packageIdInput" id="packageIdInputLabel" class="block text-[11px] font-medium text-gray-700 mb-1">Package ID:</label>
                            <input type="text" id="packageIdInput" class="w-full p-2 text-[11px] border rounded-md shadow-sm" placeholder="com.example.app">
                            <div class="flex justify-center items-center gap-2 mt-3">
                                <button id="startPackageLogBtn" class="bg-indigo-600 hover:bg-indigo-700 text-white font-semibold text-xs py-2 px-4 rounded-lg h-9">Start</button>
                                <button id="startPackageLogIosFullBtn" type="button" class="hidden whitespace-nowrap bg-violet-600 hover:bg-violet-700 text-white font-semibold text-xs py-2 px-4 rounded-lg h-9" title="iOS 26+: Start, then reopen the game (Development build) so its logs show values instead of &lt;private&gt; and Firebase DebugView is on. Every tab sees the full logs while this run of the game lasts.">Start (iOS 26+)</button>
                                <button id="clearAppDataBtn" type="button" class="whitespace-nowrap bg-white hover:bg-red-50 text-red-600 border border-red-300 font-semibold text-xs py-2 px-3 rounded-lg h-9" title="Delete all data of the selected game on the connected device (Android: pm clear; iOS: Development builds only). The game starts like a fresh install.">Clear data</button>
                                <button id="openPackageHistoryBtn" class="text-sm font-semibold py-2 px-3 rounded-lg transition-colors shadow-sm bg-slate-600 hover:bg-slate-700 text-white h-9">Recorded Log</button>
                            </div>
                            <div id="iosOsTraceToggle" class="hidden flex justify-center mt-2">
                                <button id="iosOsTraceBtn" type="button" data-on="{{ 'true' if ui_ios_os_trace else 'false' }}" class="whitespace-nowrap font-semibold text-[11px] py-1 px-3 rounded-lg border {% if ui_ios_os_trace %}bg-emerald-600 hover:bg-emerald-700 text-white border-emerald-600{% else %}bg-white hover:bg-slate-100 text-slate-700 border-slate-300{% endif %}" title="On: read iOS logs like the macOS Console app, so the game's Info/Debug lines (e.g. AppMetrica &quot;Client event is received&quot;) show too. Off: the normal syslog only. Every tab uses the same stream.">iOS Console log: {{ 'ON' if ui_ios_os_trace else 'OFF' }}</button>
                            </div>
                        </div>
                        <div class="max-w-[980px] min-h-[120px] flex flex-col justify-start">
                            <div class="flex items-center justify-between gap-3 mb-1">
                                <label class="block text-[11px] font-medium text-gray-700">Quick Select:</label>
                                <button id="reloadPackagePresetsBtn" type="button" class="text-[11px] font-semibold text-indigo-700 border border-indigo-200 bg-white hover:bg-indigo-50 rounded px-2 py-1">Reload list</button>
                            </div>
                            <div id="packageQuickSelectList" class="grid grid-cols-1 xl:grid-cols-2 gap-x-16 gap-y-1 text-[11px] text-gray-700 pt-1">
                                <span id="packageQuickSelectStatus" class="text-slate-500 italic">Loading projects...</span>
                            </div>
                        </div>
                    </div>
                </div>
            </div>

        </div>
        <!-- FOOTER -->
        <div id="appFooter" class="relative flex-shrink-0 flex items-center justify-center pt-2">
            <img src="{{ indiez_logo }}" alt="INDIEZ" class="indiez-logo h-10 w-auto select-none" draggable="false">
            <button id="toggleThemeBtn" type="button" role="switch" aria-checked="{{ 'true' if ui_dark else 'false' }}" class="theme-switch absolute right-0 bottom-0 flex items-center gap-2 text-xs font-semibold text-slate-700" title="Switch between light and dark mode">
                <span>Dark mode</span>
                <span class="theme-switch-track"><span class="theme-switch-thumb"></span></span>
                <span class="theme-switch-state">{{ 'ON' if ui_dark else 'OFF' }}</span>
            </button>
        </div>
    </div>
    
    <!-- MODALS -->
    <div id="jsonModal" class="fixed inset-0 z-50 flex items-center justify-center bg-black bg-opacity-50 hidden">
        <div class="bg-white rounded-xl shadow-lg p-6 w-1/2 h-2/3 flex flex-col">
            <div class="flex justify-between items-center border-b pb-3 mb-4">
                <h2 class="text-xl font-bold text-gray-800">Formatted JSON</h2>
                <button id="closeJsonModal" class="text-gray-500 hover:text-gray-800 text-2xl font-bold">&times;</button>
            </div>
            <div class="flex-grow overflow-auto bg-gray-800 text-white p-4 rounded-md">
                <pre><code id="jsonContent"></code></pre>
            </div>
        </div>
    </div>

    <div id="packageHistoryModal" class="fixed inset-0 z-50 flex items-center justify-center bg-black bg-opacity-50 hidden">
        <div class="bg-white shadow-lg p-4 w-screen h-screen flex flex-col">
            <div class="flex justify-between items-start border-b pb-3 mb-4">
                <div class="flex items-center gap-3 flex-wrap">
                    <h2 class="text-xl font-bold text-gray-800">Recorded Package Logs</h2>
                    <button id="loadPackageHistoryBtn" class="bg-slate-600 hover:bg-slate-700 text-white font-semibold text-xs py-2 px-4 rounded-lg h-9">Load</button>
                    <button id="loadMorePackageHistoryBtn" class="bg-slate-100 hover:bg-slate-200 text-slate-700 font-semibold text-xs py-2 px-4 rounded-lg h-9 hidden">Load More</button>
                    <button id="refreshPackageSessionsBtn" class="bg-gray-200 hover:bg-gray-300 text-gray-800 font-semibold text-xs py-2 px-4 rounded-lg h-9">Refresh Sessions</button>
                    <button id="exportPackageHistoryAllBtn" class="bg-emerald-500 hover:bg-emerald-600 text-white font-semibold text-xs py-2 px-4 rounded-lg h-9">Export Full</button>
                    <button id="exportPackageHistoryFilteredBtn" class="bg-emerald-600 hover:bg-emerald-700 text-white font-semibold text-xs py-2 px-4 rounded-lg h-9">Export Filtered</button>
                </div>
                <button id="closePackageHistoryModal" class="text-gray-500 hover:text-gray-800 text-2xl font-bold">&times;</button>
            </div>
            <div class="flex flex-col gap-4">
                <div class="grid grid-cols-1 xl:grid-cols-[260px_110px_110px_150px_1fr_1fr_1fr_1fr] gap-3 items-end">
                    <div>
                        <div class="flex items-center justify-between gap-2 mb-1">
                            <label for="packageHistorySessionSelect" class="block text-[11px] font-medium text-gray-700">Saved Sessions:</label>
                            <div id="packageHistoryPlatformSwitch" class="inline-flex rounded-md border border-slate-300 overflow-hidden text-[11px] font-semibold" title="Android and iOS sessions are listed separately">
                                <button type="button" data-platform="android" class="px-2 py-0.5">Android</button>
                                <button type="button" data-platform="ios" class="px-2 py-0.5 border-l border-slate-300">iOS</button>
                            </div>
                        </div>
                        <select id="packageHistorySessionSelect" class="w-full p-2 text-[11px] border rounded-md shadow-sm"></select>
                    </div>
                    <div>
                        <label class="block text-[11px] font-medium text-gray-700 mb-1">&nbsp;</label>
                        <button id="clearPackageHistoryBtn" class="w-full bg-red-50 hover:bg-red-100 text-red-700 border border-red-200 font-semibold text-xs py-2 px-4 rounded-lg h-9">Clear Data</button>
                    </div>
                    <div>
                        <label class="block text-[11px] font-medium text-gray-700 mb-1">&nbsp;</label>
                        <button id="clearPackageHistoryFiltersBtn" class="w-full bg-gray-100 hover:bg-gray-200 text-gray-700 border border-gray-200 font-semibold text-xs py-2 px-4 rounded-lg h-9">Clear Filter</button>
                    </div>
                    <div>
                        <label for="packageHistoryQuickFilter" class="block text-[11px] font-medium text-gray-700 mb-1">Quick Filter:</label>
                        <select id="packageHistoryQuickFilter" class="w-full p-2 text-[11px] border rounded-md shadow-sm h-9"><option value="">All</option></select>
                    </div>
                    <div>
                        <label for="packageHistoryFilterInput3" class="block text-[11px] font-medium text-gray-700 mb-1">Tag Filter:</label>
                        <input type="text" id="packageHistoryFilterInput3" class="w-full p-2 text-[11px] border rounded-md shadow-sm" placeholder="Search saved log tag...">
                    </div>
                    <div>
                        <label for="packageHistoryFilterInput" class="block text-[11px] font-medium text-gray-700 mb-1">Filter 1:</label>
                        <input type="text" id="packageHistoryFilterInput" class="w-full p-2 text-[11px] border rounded-md shadow-sm" placeholder="Search saved log text 1...">
                    </div>
                    <div>
                        <label for="packageHistoryFilterInput2" class="block text-[11px] font-medium text-gray-700 mb-1">Filter 2:</label>
                        <input type="text" id="packageHistoryFilterInput2" class="w-full p-2 text-[11px] border rounded-md shadow-sm" placeholder="Search saved log text 2...">
                    </div>
                    <div>
                        <label for="packageHistoryFilterInput4" class="block text-[11px] font-medium text-gray-700 mb-1">Filter 3:</label>
                        <input type="text" id="packageHistoryFilterInput4" class="w-full p-2 text-[11px] border rounded-md shadow-sm" placeholder="Search saved log text 3...">
                    </div>
                </div>
                <p id="packageHistoryMeta" class="text-[11px] text-gray-500">No session selected.</p>
                <div id="packageHistoryMaintenance" class="flex flex-wrap items-center gap-3 text-[11px] text-gray-600 border rounded-md px-3 py-2 bg-slate-50">
                    <span id="packageHistoryStorageInfo" class="flex-1 min-w-[280px]">Đang đọc dung lượng lịch sử…</span>
                    <button id="applyPackageRetentionBtn" type="button" class="bg-amber-500 hover:bg-amber-600 text-white font-semibold text-xs py-1.5 px-3 rounded-lg">Dọn lịch sử</button>
                    <button id="compactPackageHistoryBtn" type="button" class="bg-slate-600 hover:bg-slate-700 disabled:opacity-50 disabled:cursor-not-allowed text-white font-semibold text-xs py-1.5 px-3 rounded-lg">Compact</button>
                </div>
            </div>
            <div id="packageHistoryTableWrap" class="overflow-auto border rounded-md mt-3 flex-1">
                <table class="min-w-full bg-white">
                    <thead class="bg-gray-50 sticky top-0 z-10">
                        <tr>
                            <th class="text-left text-xs font-semibold text-gray-600 py-2 px-2 border-b">Time</th>
                            <th class="text-left text-xs font-semibold text-gray-600 py-2 px-2 border-b">Device</th>
                            <th class="text-left text-xs font-semibold text-gray-600 py-2 px-2 border-b w-[88px] max-w-[88px]">Tag</th>
                            <th class="text-left text-xs font-semibold text-gray-600 py-2 px-2 border-b">Message</th>
                        </tr>
                    </thead>
                    <tbody id="packageHistoryTableBody" class="divide-y divide-gray-200"></tbody>
                </table>
            </div>
        </div>
    </div>

    <div id="packageStreamModal" class="fixed inset-0 z-50 flex items-center justify-center bg-black bg-opacity-50 hidden">
        <div class="bg-white shadow-lg p-4 w-screen h-screen flex flex-col">
            <div class="border-b pb-2 mb-2">
                <div class="flex flex-wrap items-center gap-x-10 gap-y-1 mb-2">
                    <h2 class="text-xl font-bold text-gray-800">Package Log Stream</h2>
                    <div class="flex items-center gap-2">
                        <label for="packageStreamProjectSelect" class="text-xs font-semibold text-gray-700">Project:</label>
                        <select id="packageStreamProjectSelect" class="py-1 px-2 text-xs border rounded-md shadow-sm min-w-[240px] max-w-[360px]" title="Switch project: saves the current session and starts capturing the selected project"></select>
                    </div>
                    <div class="flex flex-wrap items-center gap-4">
                        <label class="inline-flex items-center gap-2">
                            <input id="showErrorsOnly" type="checkbox" class="h-4 w-4 text-indigo-600 border-gray-300 rounded focus:ring-indigo-500">
                            <span class="block text-xs text-gray-900">Show errors only</span>
                        </label>
                        <label class="inline-flex items-center gap-2">
                            <input id="showWarningsOnly" type="checkbox" class="h-4 w-4 text-indigo-600 border-gray-300 rounded focus:ring-indigo-500">
                            <span class="block text-xs text-gray-900">Show only Warning</span>
                        </label>
                        <label class="inline-flex items-center gap-2">
                            <input id="autoScroll" type="checkbox" checked class="h-4 w-4 text-indigo-600 border-gray-300 rounded focus:ring-indigo-500">
                            <span class="block text-xs text-gray-900">Auto-scroll</span>
                        </label>
                    </div>
                </div>
                <div class="flex flex-wrap items-end gap-x-3 gap-y-2">
                    <div class="flex items-center gap-3 shrink-0 mr-3">
                        <button id="pausePackageLogBtn" class="text-sm font-semibold py-2 px-3 rounded-lg transition-colors shadow-sm bg-amber-500 hover:bg-amber-600 text-white">Pause</button>
                        <button id="stopPackageLogBtn" class="text-sm font-semibold py-2 px-3 rounded-lg transition-colors shadow-sm bg-red-500 hover:bg-red-600 text-white">Stop</button>
                        <button id="clearPackageViewBtn" type="button" class="text-sm font-semibold py-2 px-3 rounded-lg transition-colors shadow-sm bg-gray-100 hover:bg-gray-200 text-gray-700 border border-gray-200" title="Clear the rows on screen only. Recording keeps running and Recorded Logs still have every row.">Clear log</button>
                        <button id="iosFullLogLaunchBtn" type="button" class="hidden text-sm font-semibold py-2 px-3 rounded-lg transition-colors shadow-sm bg-indigo-600 hover:bg-indigo-700 text-white" title="Development build only: reopen the game on the USB iPhone so its logs show values instead of &lt;private&gt;">Mở game (xem đủ log)</button>
                        <button id="searchPackageSessionBtn" type="button" class="text-sm font-semibold py-2 px-3 rounded-lg transition-colors shadow-sm bg-slate-600 hover:bg-slate-700 text-white" title="Search every row of this session in saved history (Filter 1-3, Tag and quick filters)">Tìm toàn session</button>
                    </div>
                    <div class="w-44">
                        <label for="packageTagFilterInput" class="block text-[11px] font-medium text-gray-700 mb-1">Tag Filter:</label>
                        <input type="text" id="packageTagFilterInput" class="w-full py-1.5 px-2 text-sm border rounded-md shadow-sm" placeholder="Tag...">
                    </div>
                    <div class="w-56">
                        <label for="packageFilterInput" class="block text-[11px] font-medium text-gray-700 mb-1">Filter 1:</label>
                        <input type="text" id="packageFilterInput" class="w-full py-1.5 px-2 text-sm border rounded-md shadow-sm" placeholder="Search text 1...">
                    </div>
                    <div class="w-56">
                        <label for="packageFilterInput2" class="block text-[11px] font-medium text-gray-700 mb-1">Filter 2:</label>
                        <input type="text" id="packageFilterInput2" class="w-full py-1.5 px-2 text-sm border rounded-md shadow-sm" placeholder="Search text 2...">
                    </div>
                    <div class="w-56">
                        <label for="packageFilterInput3" class="block text-[11px] font-medium text-gray-700 mb-1">Filter 3:</label>
                        <input type="text" id="packageFilterInput3" class="w-full py-1.5 px-2 text-sm border rounded-md shadow-sm" placeholder="Search text 3...">
                    </div>
                    <button id="clearPackageFiltersBtn" type="button" class="shrink-0 text-xs font-semibold py-2 px-3 rounded-md border border-gray-200 bg-gray-100 hover:bg-gray-200 text-gray-700" title="Clear Tag, Filter 1-3 and the quick filter">Clear filter</button>
                </div>
            </div>
            <div id="packageDbWarning" class="hidden mb-2 rounded-md border border-red-300 bg-red-50 px-3 py-2 text-xs font-semibold text-red-700"></div>
            <div class="flex-1 flex gap-3" style="min-height: 0;">
                <div id="packageQuickFilterPanel" class="w-40 shrink-0 overflow-y-auto border-r pr-2 pt-1 flex flex-col gap-y-2 text-xs text-gray-700">
                    <label class="inline-flex items-center gap-2">
                        <input type="radio" name="tagQuickFilter" value="" checked class="h-4 w-4 text-indigo-600 border-gray-300 focus:ring-indigo-500">
                        <span>All</span>
                    </label>
                    <div id="packageQuickFilterList" class="flex flex-col gap-y-2"></div>
                    <button id="editPackageQuickFiltersBtn" type="button" class="self-start mt-1 text-[11px] font-semibold text-indigo-600 hover:text-indigo-800 hover:underline">Edit filters…</button>
                </div>
            <div class="relative flex-1 flex flex-col min-w-0" style="min-height: 0;">
            <div id="packageOlderStatus" class="hidden absolute left-4 top-9 z-20 rounded bg-slate-700 px-2 py-1 text-[11px] text-white shadow"></div>
            <button id="packageNewRowsBtn" type="button" class="hidden bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold py-1.5 px-3 rounded-full shadow">New rows</button>
            <div id="packageLogContainer" class="overflow-auto flex-1 border rounded-md" style="min-height: 0;">
                <table id="packageLogTableLive" class="min-w-full bg-white">
                   <thead class="bg-gray-50 sticky top-0 z-10">
                        <tr>
                            <th class="text-left text-xs font-semibold text-gray-600 py-1.5 px-2 border-b time-header resizable col-time">Time<div class="resizer" data-col="time"></div></th>
                            <th class="text-left text-xs font-semibold text-gray-600 py-1.5 pr-1 pl-2 border-b tag-header resizable col-tag">Tag<div class="resizer" data-col="tag"></div></th>
                            <th class="text-left text-xs font-semibold text-gray-600 py-1.5 pl-1 pr-3 border-b resizable col-message">Message<div class="resizer" data-col="message"></div></th>
                        </tr>
                    </thead>
                    <tbody id="packageLogTableBody"></tbody>
                </table>
            </div>
            </div>
            </div>
        </div>
    </div>

    <div id="packageQuickFilterEditor" class="fixed inset-0 flex items-center justify-center bg-black bg-opacity-50 hidden" style="z-index: 70;">
        <div class="bg-white rounded-xl shadow-lg p-5 w-[min(1000px,96vw)] max-h-[90vh] flex flex-col">
            <div class="flex justify-between items-start gap-4 border-b pb-3 mb-3">
                <div>
                    <h2 class="text-lg font-bold text-gray-800">Quick Filters – <span id="packageQuickFilterEditorPlatform">Android</span></h2>
                    <p class="text-[11px] text-gray-500 mt-1">Mỗi ô giống ô lọc tương ứng phía trên: Tag tìm trong tag, Filter 1 / 2 / 3 tìm trên toàn bộ dòng log. Dòng log phải khớp tất cả ô đã điền, ô trống thì bỏ qua. Android và iOS có danh sách riêng, lưu trên máy này, không ảnh hưởng preset.</p>
                </div>
                <button id="closePackageQuickFilterEditor" type="button" class="text-gray-500 hover:text-gray-800 text-2xl font-bold">&times;</button>
            </div>
            <div class="overflow-auto flex-1 border rounded-md" style="min-height: 0;">
                <table class="min-w-full bg-white text-xs">
                    <thead class="bg-gray-50 sticky top-0 z-10">
                        <tr>
                            <th class="text-left font-semibold text-gray-600 py-2 px-2 border-b">Name</th>
                            <th class="qf-tag-col text-left font-semibold text-gray-600 py-2 px-2 border-b">Tag</th>
                            <th class="text-left font-semibold text-gray-600 py-2 px-2 border-b">Filter 1</th>
                            <th class="text-left font-semibold text-gray-600 py-2 px-2 border-b">Filter 2</th>
                            <th class="text-left font-semibold text-gray-600 py-2 px-2 border-b">Filter 3</th>
                            <th class="py-2 px-2 border-b"></th>
                        </tr>
                    </thead>
                    <tbody id="packageQuickFilterEditorBody"></tbody>
                </table>
            </div>
            <p id="packageQuickFilterEditorError" class="hidden mt-2 text-xs font-semibold text-red-600"></p>
            <div class="flex flex-wrap justify-between gap-2 mt-3">
                <div class="flex gap-2">
                    <button id="addPackageQuickFilterBtn" type="button" class="text-xs font-semibold py-2 px-3 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white">+ Add filter</button>
                    <button id="resetPackageQuickFiltersBtn" type="button" class="text-xs font-semibold py-2 px-3 rounded-lg bg-gray-100 hover:bg-gray-200 text-gray-700 border border-gray-200">Reset to defaults</button>
                    <button id="exportPackageQuickFiltersBtn" type="button" class="text-xs font-semibold py-2 px-3 rounded-lg bg-gray-100 hover:bg-gray-200 text-gray-700 border border-gray-200" title="Save this list to a .json file (backup or share)">Export</button>
                    <button id="importPackageQuickFiltersBtn" type="button" class="text-xs font-semibold py-2 px-3 rounded-lg bg-gray-100 hover:bg-gray-200 text-gray-700 border border-gray-200" title="Load a list from an exported .json file (replaces this list after Save)">Import</button>
                    <input type="file" id="packageQuickFilterImportInput" accept=".json,application/json" class="hidden">
                </div>
                <div class="flex gap-2">
                    <button id="cancelPackageQuickFilterEditor" type="button" class="text-xs font-semibold py-2 px-3 rounded-lg bg-gray-100 hover:bg-gray-200 text-gray-700 border border-gray-200">Cancel</button>
                    <button id="savePackageQuickFiltersBtn" type="button" class="text-xs font-semibold py-2 px-4 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white">Save</button>
                </div>
            </div>
        </div>
    </div>

    <div id="deviceNamesModal" class="fixed inset-0 z-50 flex items-center justify-center bg-black bg-opacity-50 hidden">
        <div class="bg-white rounded-xl shadow-lg p-5 flex flex-col" style="width: min(860px, 96vw); max-height: 88vh;">
            <div class="flex justify-between items-center border-b pb-3 mb-3">
                <h2 class="text-lg font-bold text-gray-800">Devices</h2>
                <a id="btnOpenSheet_DeviceNames" href="{{ device_names_sheet_url }}" target="_blank" rel="noopener" onclick="return openLoadAdsSheet(event, '/api/devices/open-sheet')" class="ml-auto mr-4 bg-emerald-600 hover:bg-emerald-700 text-white font-semibold py-2 px-3 rounded shadow text-xs no-underline">Open Sheet</a>
                <button id="closeDeviceNamesModal" type="button" class="text-gray-500 hover:text-gray-800 text-2xl font-bold leading-none" aria-label="Close">&times;</button>
            </div>
            <form id="deviceNamesForm" class="flex flex-wrap items-end gap-2 mb-2">
                <label class="text-xs font-semibold text-gray-700">Platform
                    <select id="deviceNamePlatform" class="mt-1 block py-1.5 px-2 text-sm border rounded-md">
                        <option value="android">Android</option>
                        <option value="ios">iOS</option>
                    </select>
                </label>
                <label class="text-xs font-semibold text-gray-700 flex-1" style="min-width: 260px;">Device ID
                    <input id="deviceNameId" type="text" autocomplete="off" spellcheck="false" placeholder="ID trong adb devices, hoặc UDID của iPhone" class="mt-1 block w-full py-1.5 px-2 text-sm font-mono border rounded-md">
                </label>
                <label class="text-xs font-semibold text-gray-700" style="width: 200px;">Tên device
                    <input id="deviceNameText" type="text" autocomplete="off" maxlength="60" placeholder="Ví dụ: iPhone 12" class="mt-1 block w-full py-1.5 px-2 text-sm border rounded-md">
                </label>
                <button id="deviceNameSave" type="submit" class="text-sm font-semibold py-2 px-4 rounded-lg shadow-sm bg-indigo-600 hover:bg-indigo-700 text-white">Lưu</button>
            </form>
            <p class="text-xs text-gray-500 mb-1">Danh sách chung của cả team. Thêm, sửa hay xóa ở đây thì mọi máy đều đổi theo (trong khoảng 10 phút).</p>
            <p id="deviceNamesMessage" class="text-xs mb-2" style="min-height: 1rem;"></p>
            <div class="overflow-auto border rounded-md">
                <table class="w-full text-sm">
                    <thead class="text-left text-xs text-gray-500 border-b bg-gray-50"><tr>
                        <th class="py-2 px-3">Tên</th><th class="px-3">Device ID</th><th class="px-3">Platform</th><th class="px-3">Danh sách</th><th class="px-3">Trạng thái</th><th class="px-3"></th>
                    </tr></thead>
                    <tbody id="deviceNamesBody"></tbody>
                </table>
            </div>
        </div>
    </div>

    <div id="logDetailModal" class="fixed inset-0 z-50 flex items-center justify-center bg-black bg-opacity-50 hidden">
        <div class="bg-white rounded-xl shadow-lg p-4 flex flex-col" style="width: 97vw; height: 95vh;">
            <div class="flex justify-between items-center border-b pb-3 mb-4">
                <h2 class="text-xl font-bold text-gray-800">Log Details</h2>
                <div class="flex items-center gap-3">
                    <button id="convertLogJsonBtn" class="text-sm bg-indigo-600 hover:bg-indigo-700 text-white font-semibold py-2 px-3 rounded">Convert to JSON</button>
                    <button id="closeLogDetailModal" class="text-gray-500 hover:text-gray-800 text-2xl font-bold">&times;</button>
                </div>
            </div>
            <div class="flex-grow overflow-auto bg-gray-50 p-4 rounded-md border">
                <pre id="logDetailContent" class="text-sm font-mono whitespace-pre-wrap text-gray-800 select-text"></pre>
            </div>
        </div>
    </div>

    <!-- SCRIPTS -->
    <script>
        const socket = typeof window.io === 'function'
            ? window.io()
            : { on() { return this; }, emit() { return this; } };
        let currentTab = 'LoadAdsExt';
        // --- UI zoom (text size) ---
        // Scales the root font size, so every rem-based size (Tailwind text,
        // padding, gaps) follows; the level is saved on the server because the
        // desktop webview does not keep localStorage between launches.
        var UI_ZOOM_LEVELS = [0.7, 0.75, 0.8, 0.85, 0.9, 1, 1.1, 1.25, 1.4];
        var UI_DEFAULT_ZOOM = {{ ui_default_zoom }};
        var currentUiZoom = Number(document.documentElement.dataset.uiZoom) || UI_DEFAULT_ZOOM;
        var uiZoomSaveTimer = null;
        function renderUiZoomLabel() {
            const label = document.getElementById('uiZoomReset');
            if (label) label.textContent = `${Math.round(currentUiZoom * 100)}%`;
        }
        function applyUiZoom(level) {
            currentUiZoom = level;
            document.documentElement.style.fontSize = `${16 * level}px`;
            document.documentElement.dataset.uiZoom = String(level);
            renderUiZoomLabel();
            if (typeof schedulePackageViewportRender === 'function') schedulePackageViewportRender();
            clearTimeout(uiZoomSaveTimer);
            uiZoomSaveTimer = setTimeout(() => {
                fetch('/api/ui-settings', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ zoom: level }),
                }).catch(() => {});
            }, 300);
        }
        function stepUiZoom(direction) {
            let index = UI_ZOOM_LEVELS.indexOf(currentUiZoom);
            if (index < 0) index = UI_ZOOM_LEVELS.indexOf(UI_DEFAULT_ZOOM);
            index = Math.max(0, Math.min(UI_ZOOM_LEVELS.length - 1, index + direction));
            applyUiZoom(UI_ZOOM_LEVELS[index]);
        }
        document.getElementById('uiZoomOut')?.addEventListener('click', () => stepUiZoom(-1));
        document.getElementById('uiZoomIn')?.addEventListener('click', () => stepUiZoom(1));
        document.getElementById('uiZoomReset')?.addEventListener('click', () => applyUiZoom(UI_DEFAULT_ZOOM));
        document.addEventListener('keydown', (e) => {
            if (!(e.ctrlKey || e.metaKey) || e.altKey) return;
            if (e.key === '-' || e.key === '_') { e.preventDefault(); stepUiZoom(-1); }
            else if (e.key === '=' || e.key === '+') { e.preventDefault(); stepUiZoom(1); }
            else if (e.key === '0') { e.preventDefault(); applyUiZoom(UI_DEFAULT_ZOOM); }
        });
        renderUiZoomLabel();

        // Hide Top / Show Top: collapses the header card to give the tables more
        // room; saved on the server like the zoom level.
        function applyTopHidden(hidden) {
            document.getElementById('appHeader')?.classList.toggle('hidden', hidden);
            const btn = document.getElementById('toggleTopBtn');
            if (btn) btn.textContent = hidden ? 'Show Top' : 'Hide Top';
            if (typeof schedulePackageViewportRender === 'function') schedulePackageViewportRender();
            fetch('/api/ui-settings', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ hide_top: hidden }),
            }).catch(() => {});
        }
        // iOS Info/Debug logs: os_trace (like macOS Console) or plain syslog.
        // Saved on the server; the iOS log reader restarts in the new mode.
        function renderIosOsTraceBtn(on) {
            const btn = document.getElementById('iosOsTraceBtn');
            if (!btn) return;
            btn.dataset.on = on ? 'true' : 'false';
            btn.textContent = `iOS Console log: ${on ? 'ON' : 'OFF'}`;
            const onCls = ['bg-emerald-600', 'hover:bg-emerald-700', 'text-white', 'border-emerald-600'];
            const offCls = ['bg-white', 'hover:bg-slate-100', 'text-slate-700', 'border-slate-300'];
            btn.classList.remove(...(on ? offCls : onCls));
            btn.classList.add(...(on ? onCls : offCls));
        }
        socket.on('ios_os_trace_mode', (data) => renderIosOsTraceBtn(Boolean(data && data.on)));
        document.getElementById('iosOsTraceBtn')?.addEventListener('click', (event) => {
            const btn = event.currentTarget;
            const wasOn = btn.dataset.on === 'true';
            btn.disabled = true;
            fetch('/api/ui-settings', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ ios_os_trace: !wasOn }),
            }).then((res) => res.json()).then((data) => {
                renderIosOsTraceBtn(data && typeof data.ios_os_trace === 'boolean' ? data.ios_os_trace : wasOn);
            }).catch(() => renderIosOsTraceBtn(wasOn)).finally(() => { btn.disabled = false; });
        });
        document.getElementById('toggleTopBtn')?.addEventListener('click', () => {
            applyTopHidden(!document.getElementById('appHeader')?.classList.contains('hidden'));
        });

        // Dark Mode / Light Mode: a class on <html> switches the dark overrides
        // in the stylesheet; saved on the server like the zoom level.
        function applyUiTheme(dark) {
            document.documentElement.classList.toggle('dark', dark);
            const btn = document.getElementById('toggleThemeBtn');
            if (btn) {
                btn.setAttribute('aria-checked', dark ? 'true' : 'false');
                btn.querySelector('.theme-switch-state').textContent = dark ? 'ON' : 'OFF';
            }
            if (typeof perfRender === 'function') perfRender();
            // Services Checker runs on its own port: tell its frame to switch too.
            const servicesFrame = document.getElementById('servicesCheckerFrame');
            if (servicesFrame?.contentWindow && servicesFrame.src) {
                try {
                    servicesFrame.contentWindow.postMessage({ type: 'eventinspector-theme', dark }, new URL(servicesFrame.src).origin);
                } catch (_) {}
            }
            fetch('/api/ui-settings', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ theme: dark ? 'dark' : 'light' }),
            }).catch(() => {});
        }
        document.getElementById('toggleThemeBtn')?.addEventListener('click', () => {
            applyUiTheme(!document.documentElement.classList.contains('dark'));
        });

        // --- Package Log quick filters ---
        // User-editable lists saved per platform on this machine
        // (package_quick_filters_<platform>.json, not preset data).  A filter
        // works like the boxes above the table: Tag (Android only) must be in
        // the tag; Message 1 and Message 2 must each be in the whole log line.
        var packageQuickFilters = {{ package_quick_filters|tojson }};
        var packageQuickFilterDefaults = {{ package_quick_filter_defaults|tojson }};
        var packageQuickFilterDraft = [];
        var packageQuickFilterEditorPlatform = 'android';
        function qfEsc(value) {
            return String(value ?? '').replace(/[&<>"']/g, ch => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[ch]));
        }
        function quickFilterPlatform() {
            return activePlatform === 'ios' ? 'ios' : 'android';
        }
        function availableQuickFilters() {
            return (packageQuickFilters && packageQuickFilters[quickFilterPlatform()]) || [];
        }
        function resolveQuickFilter(id) {
            if (!id) return null;
            const item = availableQuickFilters().find(f => f.id === id);
            if (!item) return null;
            // Matching is never case sensitive.
            const norm = text => String(text || '').trim().toLowerCase();
            const tag = quickFilterPlatform() === 'ios' ? '' : norm(item.tag);
            const terms = [norm(item.message1), norm(item.message2), norm(item.message3)].filter(Boolean);
            if (!tag && !terms.length) return null;
            return { tag, terms };
        }
        function quickFilterTitle(item) {
            const parts = [];
            if (item.tag && quickFilterPlatform() !== 'ios') parts.push(`Tag: ${item.tag}`);
            if (item.message1) parts.push(`Filter 1: ${item.message1}`);
            if (item.message2) parts.push(`Filter 2: ${item.message2}`);
            if (item.message3) parts.push(`Filter 3: ${item.message3}`);
            return parts.join(' · ');
        }
        function renderPackageQuickFilters() {
            const list = document.getElementById('packageQuickFilterList');
            if (!list) return;
            const checked = document.querySelector('input[name="tagQuickFilter"]:checked')?.value || '';
            const items = availableQuickFilters();
            list.innerHTML = items.map(f => `<label class="inline-flex items-center gap-2 min-w-0" title="${qfEsc(quickFilterTitle(f))}"><input type="radio" name="tagQuickFilter" value="${qfEsc(f.id)}" class="h-4 w-4 shrink-0 text-indigo-600 border-gray-300 focus:ring-indigo-500"><span class="truncate">${qfEsc(f.name)}</span></label>`).join('');
            const keep = items.some(f => f.id === checked) ? checked : '';
            const radio = Array.from(document.querySelectorAll('input[name="tagQuickFilter"]')).find(r => r.value === keep);
            if (radio) radio.checked = true;
            renderHistoryQuickFilterOptions();
        }
        // Recorded Logs show one platform at a time; its quick filters come
        // from that platform's list.
        var packageHistoryPlatform = 'android';
        function historyQuickFilters() {
            return (packageQuickFilters && packageQuickFilters[packageHistoryPlatform]) || [];
        }
        function renderHistoryQuickFilterOptions() {
            const select = document.getElementById('packageHistoryQuickFilter');
            if (!select) return;
            const current = select.value;
            const items = historyQuickFilters();
            select.innerHTML = '<option value="">All</option>' + items.map(f => `<option value="${qfEsc(f.id)}">${qfEsc(f.name)}</option>`).join('');
            select.value = items.some(f => f.id === current) ? current : '';
        }

        function renderQuickFilterEditor() {
            const body = document.getElementById('packageQuickFilterEditorBody');
            if (!body) return;
            const isIos = packageQuickFilterEditorPlatform === 'ios';
            document.querySelectorAll('.qf-tag-col').forEach(el => el.classList.toggle('hidden', isIos));
            const title = document.getElementById('packageQuickFilterEditorPlatform');
            if (title) title.textContent = isIos ? 'iOS' : 'Android';
            if (!packageQuickFilterDraft.length) {
                body.innerHTML = '<tr><td colspan="7" class="py-6 text-center text-gray-400">No filters. Add one or reset to defaults.</td></tr>';
                return;
            }
            const input = 'w-full p-1.5 border rounded-md';
            const last = packageQuickFilterDraft.length - 1;
            body.innerHTML = packageQuickFilterDraft.map((f, i) => `<tr class="border-b align-middle">
                <td class="p-1.5 w-44"><input data-i="${i}" data-field="name" value="${qfEsc(f.name)}" maxlength="40" class="${input}"></td>
                <td class="p-1.5${isIos ? ' hidden' : ''}"><input data-i="${i}" data-field="tag" value="${qfEsc(f.tag)}" maxlength="200" placeholder="Tag..." class="${input} font-mono"></td>
                <td class="p-1.5"><input data-i="${i}" data-field="message1" value="${qfEsc(f.message1)}" maxlength="200" placeholder="Search text 1..." class="${input} font-mono"></td>
                <td class="p-1.5"><input data-i="${i}" data-field="message2" value="${qfEsc(f.message2)}" maxlength="200" placeholder="Search text 2..." class="${input} font-mono"></td>
                <td class="p-1.5"><input data-i="${i}" data-field="message3" value="${qfEsc(f.message3)}" maxlength="200" placeholder="Search text 3..." class="${input} font-mono"></td>
                <td class="p-1.5 whitespace-nowrap text-right">
                    <button type="button" data-i="${i}" data-action="up" class="px-2 py-1 rounded hover:bg-gray-100 disabled:opacity-30" title="Move up"${i === 0 ? ' disabled' : ''}>↑</button>
                    <button type="button" data-i="${i}" data-action="down" class="px-2 py-1 rounded hover:bg-gray-100 disabled:opacity-30" title="Move down"${i === last ? ' disabled' : ''}>↓</button>
                    <button type="button" data-i="${i}" data-action="delete" class="px-2 py-1 rounded text-red-600 hover:bg-red-50" title="Delete">✕</button>
                </td></tr>`).join('');
        }
        function showQuickFilterEditorError(message, isInfo = false) {
            const el = document.getElementById('packageQuickFilterEditorError');
            if (!el) return;
            el.textContent = message || '';
            el.classList.toggle('hidden', !message);
            el.classList.toggle('text-red-600', !isInfo);
            el.classList.toggle('text-emerald-700', isInfo);
        }
        function openQuickFilterEditor() {
            packageQuickFilterEditorPlatform = quickFilterPlatform();
            packageQuickFilterDraft = availableQuickFilters().map(f => ({ ...f }));
            showQuickFilterEditorError('');
            renderQuickFilterEditor();
            document.getElementById('packageQuickFilterEditor')?.classList.remove('hidden');
        }
        function closeQuickFilterEditor() {
            document.getElementById('packageQuickFilterEditor')?.classList.add('hidden');
        }
        function saveQuickFilterEditor() {
            const platform = packageQuickFilterEditorPlatform;
            const filters = packageQuickFilterDraft.map(f => ({ ...f, tag: platform === 'ios' ? '' : String(f.tag || '').trim() }));
            for (let i = 0; i < filters.length; i++) {
                const f = filters[i];
                if (!String(f.name || '').trim()) return showQuickFilterEditorError(`Row ${i + 1}: name is empty.`);
                if (![f.tag, f.message1, f.message2, f.message3].some(v => String(v || '').trim())) {
                    return showQuickFilterEditorError(`Row ${i + 1} (${f.name}): fill at least one filter box.`);
                }
            }
            showQuickFilterEditorError('');
            fetch('/api/package-quick-filters', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ platform, filters }),
            })
                .then(r => r.json())
                .then(data => {
                    if (!data.ok) throw new Error(data.error || 'save_failed');
                    packageQuickFilters[platform] = data.filters || [];
                    renderPackageQuickFilters();
                    if (typeof renderPackageLogTable === 'function') renderPackageLogTable(true);
                    closeQuickFilterEditor();
                })
                .catch(err => showQuickFilterEditorError(`Could not save: ${err.message || err}`));
        }
        document.getElementById('editPackageQuickFiltersBtn')?.addEventListener('click', openQuickFilterEditor);
        document.getElementById('closePackageQuickFilterEditor')?.addEventListener('click', closeQuickFilterEditor);
        document.getElementById('cancelPackageQuickFilterEditor')?.addEventListener('click', closeQuickFilterEditor);
        document.getElementById('savePackageQuickFiltersBtn')?.addEventListener('click', saveQuickFilterEditor);
        document.getElementById('addPackageQuickFilterBtn')?.addEventListener('click', () => {
            const id = 'f' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
            packageQuickFilterDraft.push({ id, name: 'New filter', tag: '', message1: '', message2: '', message3: '' });
            renderQuickFilterEditor();
            const inputs = document.querySelectorAll('#packageQuickFilterEditorBody input[data-field="name"]');
            inputs[inputs.length - 1]?.select();
        });
        document.getElementById('resetPackageQuickFiltersBtn')?.addEventListener('click', () => {
            packageQuickFilterDraft = ((packageQuickFilterDefaults || {})[packageQuickFilterEditorPlatform] || []).map(f => ({ ...f }));
            showQuickFilterEditorError('');
            renderQuickFilterEditor();
        });
        // In the desktop app the server opens the native Save dialog; in a
        // browser the page asks for a location itself (save picker, or a
        // normal download where the picker is not available).
        var packageNativeFileDialog = {{ 'true' if native_file_dialog else 'false' }};
        // Load Ads "Open Sheet": a browser follows the link itself; the desktop
        // window cannot open new tabs, so the server opens the default browser.
        function openLoadAdsSheet(event, api = '/api/load-ads/open-sheet') {
            if (!packageNativeFileDialog) return true;
            event.preventDefault();
            const url = event.currentTarget.href;
            fetch(api, { method: 'POST' })
                .then(r => r.json())
                .then(data => { if (!data.ok) window.open(url, '_blank'); })
                .catch(() => window.open(url, '_blank'));
            return false;
        }
        async function exportQuickFilters() {
            const platform = packageQuickFilterEditorPlatform;
            const filters = packageQuickFilterDraft.map(f => ({ ...f, tag: platform === 'ios' ? '' : f.tag }));
            const post = (extra) => fetch('/api/package-quick-filters/export', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ platform, filters, ...extra }),
            }).then(r => r.json()).then(data => {
                if (!data.ok && !data.cancelled) throw new Error(data.error || 'export_failed');
                return data;
            });
            try {
                if (packageNativeFileDialog) {
                    const data = await post({});
                    if (!data.cancelled) showQuickFilterEditorError(`Exported ${data.count} filters to ${data.path}`, true);
                    return;
                }
                const stamp = new Date().toISOString().slice(0, 19).replace(/[-:]/g, '').replace('T', '_');
                const suggestedName = `quick_filters_${platform}_${stamp}.json`;
                let handle = null;
                if (typeof window.showSaveFilePicker === 'function') {
                    // Ask for the location first, while the click still counts as a user action.
                    try {
                        handle = await window.showSaveFilePicker({
                            suggestedName,
                            types: [{ description: 'JSON file', accept: { 'application/json': ['.json'] } }],
                        });
                    } catch (err) {
                        if (err && err.name === 'AbortError') return;
                        handle = null;
                    }
                }
                const data = await post({ download: true });
                if (handle) {
                    const writable = await handle.createWritable();
                    await writable.write(data.content);
                    await writable.close();
                    showQuickFilterEditorError(`Exported ${data.count} filters to ${handle.name}`, true);
                    return;
                }
                const url = URL.createObjectURL(new Blob([data.content], { type: 'application/json' }));
                const link = document.createElement('a');
                link.href = url;
                link.download = suggestedName;
                document.body.appendChild(link);
                link.click();
                link.remove();
                setTimeout(() => URL.revokeObjectURL(url), 1000);
                showQuickFilterEditorError(`Exported ${data.count} filters as ${suggestedName} (browser download).`, true);
            } catch (err) {
                showQuickFilterEditorError(`Could not export: ${err.message || err}`);
            }
        }
        function importQuickFilters(file) {
            if (!file) return;
            const platform = packageQuickFilterEditorPlatform;
            const reader = new FileReader();
            reader.onload = () => {
                let data;
                try {
                    data = JSON.parse(String(reader.result || ''));
                } catch (err) {
                    showQuickFilterEditorError('Could not import: the file is not valid JSON.');
                    return;
                }
                fetch('/api/package-quick-filters/import', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ platform, data }),
                })
                    .then(r => r.json())
                    .then(result => {
                        if (!result.ok) {
                            if (result.error === 'wrong_platform') {
                                throw new Error(`this file is for ${result.file_platform === 'ios' ? 'iOS' : 'Android'}; open the filters of that platform to import it`);
                            }
                            throw new Error(result.error || 'import_failed');
                        }
                        packageQuickFilterDraft = (result.filters || []).map(f => ({ ...f }));
                        renderQuickFilterEditor();
                        showQuickFilterEditorError(`Imported ${packageQuickFilterDraft.length} filters from ${file.name}. Press Save to replace the current list.`, true);
                    })
                    .catch(err => showQuickFilterEditorError(`Could not import: ${err.message || err}`));
            };
            reader.onerror = () => showQuickFilterEditorError('Could not read the file.');
            reader.readAsText(file);
        }
        document.getElementById('exportPackageQuickFiltersBtn')?.addEventListener('click', exportQuickFilters);
        document.getElementById('importPackageQuickFiltersBtn')?.addEventListener('click', () => {
            const input = document.getElementById('packageQuickFilterImportInput');
            if (!input) return;
            input.value = '';
            input.click();
        });
        document.getElementById('packageQuickFilterImportInput')?.addEventListener('change', (e) => {
            importQuickFilters(e.target.files && e.target.files[0]);
        });
        (function bindQuickFilterEditorBody() {
            const body = document.getElementById('packageQuickFilterEditorBody');
            if (!body) return;
            const update = (e) => {
                const el = e.target;
                const i = Number(el.dataset.i);
                const field = el.dataset.field;
                if (!field || !packageQuickFilterDraft[i]) return;
                packageQuickFilterDraft[i][field] = el.value;
            };
            body.addEventListener('input', update);
            body.addEventListener('change', update);
            body.addEventListener('click', (e) => {
                const btn = e.target.closest('button[data-action]');
                if (!btn) return;
                const i = Number(btn.dataset.i);
                const list = packageQuickFilterDraft;
                if (btn.dataset.action === 'delete') list.splice(i, 1);
                else if (btn.dataset.action === 'up' && i > 0) [list[i - 1], list[i]] = [list[i], list[i - 1]];
                else if (btn.dataset.action === 'down' && i < list.length - 1) [list[i + 1], list[i]] = [list[i], list[i + 1]];
                renderQuickFilterEditor();
            });
        })();

        let selectedDevice = 'all';

        // --- Common Elements ---
        const deviceListEl = document.getElementById('deviceList');
        const pauseBtn = document.getElementById('pauseBtn');
        const jsonModal = document.getElementById('jsonModal');
        const closeJsonModal = document.getElementById('closeJsonModal');
        const jsonContent = document.getElementById('jsonContent');
        const logDetailModal = document.getElementById('logDetailModal');
        const closeLogDetailModal = document.getElementById('closeLogDetailModal');
        const logDetailContent = document.getElementById('logDetailContent');
        const convertLogJsonBtn = document.getElementById('convertLogJsonBtn');
        const deviceFilter = document.getElementById('deviceFilter');
        const clearAllBtn = document.getElementById('clearAllBtn');
        const restartAppBtn = document.getElementById('restartAppBtn');
        const platformBtn = document.getElementById('platformBtn');
        const platformModal = document.getElementById('platformModal');
        const installationIdGameEl = document.getElementById('installationIdGame');
        const installationIdValueEl = document.getElementById('installationIdValue');
        const copyInstallationIdBtn = document.getElementById('copyInstallationIdBtn');
        let activePlatform = localStorage.getItem('eventInspectorPlatform') || '';
        renderPackageQuickFilters();
        let sdkCheckPresets = {{ sdk_check_presets | tojson }};
        let brightSkadLastPayload = null;
        // Keep SDK Check state declarations above the platform/bootstrap code.
        // setActivePlatform() runs during initial page setup, before the rest
        // of the SDK Check handlers are registered.  A later `let` declaration
        // leaves the binding in the temporal dead zone and breaks platform
        // switching with `Cannot access 'sdkCheckRunning' before
        // initialization`.
        let sdkCheckRunning = false;
        let sdkCheckClearPending = false;
        socket.on('connect', () => {
            if (!activePlatform) return;
            socket.emit('set_platform', {
                platform: activePlatform === 'ios' ? 'ios' : 'android',
                reset: false,
            });
        });
        let installationIdState = {
            device_id: '',
            device_name: '',
            package_id: '',
            game_code: '',
            installation_id: '',
            platform: 'android',
        };

        function platformLabel(platform) {
            return platform === 'ios' ? 'iOS' : 'Android';
        }

        async function copyTextToClipboard(text) {
            const value = String(text || '');
            if (!value) return false;

            if (navigator.clipboard && typeof navigator.clipboard.writeText === 'function') {
                try {
                    await navigator.clipboard.writeText(value);
                    return true;
                } catch (err) {
                    console.warn('Clipboard API copy failed, using fallback', err);
                }
            }

            const textarea = document.createElement('textarea');
            textarea.value = value;
            textarea.setAttribute('readonly', '');
            textarea.style.position = 'fixed';
            textarea.style.top = '0';
            textarea.style.left = '0';
            textarea.style.opacity = '0';
            document.body.appendChild(textarea);
            textarea.focus();
            textarea.select();
            textarea.setSelectionRange(0, textarea.value.length);
            let copied = false;
            try {
                copied = typeof document.execCommand === 'function' && document.execCommand('copy');
            } catch (err) {
                console.warn('Clipboard fallback failed', err);
            } finally {
                document.body.removeChild(textarea);
            }
            if (copied) return true;
            // The Windows app (Qt WebEngine) blocks both ways above; the local
            // server on the same computer sets the clipboard instead.
            if (['127.0.0.1', 'localhost', '[::1]'].includes(location.hostname)) {
                try {
                    const res = await fetch('/api/clipboard', {
                        method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ text: value }),
                    });
                    return !!(await res.json()).ok;
                } catch (err) {
                    console.warn('Server clipboard failed', err);
                }
            }
            return false;
        }

        function showPlatformModal() {
            platformModal?.classList.remove('hidden');
            platformModal?.classList.add('flex');
        }

        function hidePlatformModal() {
            platformModal?.classList.add('hidden');
            platformModal?.classList.remove('flex');
        }

        function resetSelectedDeviceFilter() {
            selectedDevice = 'all';
            if (deviceFilter) deviceFilter.value = 'all';
        }

        function resetDeviceStatusUi(platform = activePlatform) {
            resetSelectedDeviceFilter();
            if (deviceFilter) {
                deviceFilter.replaceChildren(new Option('All Devices', 'all'));
            }
            if (!deviceListEl) return;
            const message = platform === 'ios'
                ? 'Waiting... (iOS: connect a trusted USB device)'
                : 'Waiting... (ADB: connect an Android device)';
            deviceListEl.replaceChildren();
            const waiting = document.createElement('p');
            waiting.className = 'text-orange-500';
            waiting.textContent = message;
            deviceListEl.appendChild(waiting);
        }

        function syncPlatformUi() {
            const platform = activePlatform === 'ios' ? 'ios' : 'android';
            document.getElementById('startPackageLogIosFullBtn')?.classList.toggle('hidden', platform !== 'ios');
            document.getElementById('iosOsTraceToggle')?.classList.toggle('hidden', platform !== 'ios');
            document.querySelectorAll('.sdk-check-panel').forEach(panel => {
                panel.classList.toggle('hidden', panel.getAttribute('data-sdk-platform') !== platform);
            });
            const sdkPresetPanel = document.getElementById('sdkCheckPresetPanel');
            if (sdkPresetPanel) sdkPresetPanel.classList.remove('hidden');
            document.querySelectorAll('[data-ios-hidden-source="appmetrica"]').forEach(el => {
                el.classList.toggle('hidden', platform === 'ios');
                const radio = el.querySelector('input[type="radio"]');
                if (platform === 'ios' && radio?.checked) {
                    const allRadio = document.querySelector('input[name="validatorSourceFilter"][value="all"]');
                    if (allRadio) allRadio.checked = true;
                }
            });
            const packageLabel = document.getElementById('packageIdInputLabel');
            const packageInput = document.getElementById('packageIdInput');
            if (packageLabel) packageLabel.textContent = platform === 'ios' ? 'Bundle Search:' : 'Package ID:';
            if (packageInput) packageInput.placeholder = platform === 'ios' ? 'PixelArt' : 'com.example.app';
            document.querySelectorAll('.package-id-checkbox').forEach(cb => {
                const label = cb.closest('label');
                const text = label?.querySelector('span');
                const platformValue = platform === 'ios' ? cb.dataset.iosValue : cb.dataset.androidValue;
                const quickLabel = platform === 'ios' ? cb.dataset.iosLabel : cb.dataset.androidLabel;
                if (label) label.classList.toggle('hidden', !platformValue);
                if (platformValue) cb.value = platformValue;
                if (text && quickLabel) text.textContent = quickLabel;
                if (!platformValue) cb.checked = false;
            });
            const sdkBadge = document.getElementById('sdkCheckPlatformBadge');
            if (sdkBadge) sdkBadge.textContent = `${platformLabel(platform)} Table`;

            const packageTagInput = document.getElementById('packageTagFilterInput');
            if (packageTagInput) {
                const isIos = platform === 'ios';
                packageTagInput.disabled = isIos;
                packageTagInput.placeholder = isIos ? 'Tag filter unavailable on iOS' : 'Tag...';
                packageTagInput.classList.toggle('bg-gray-100', isIos);
                packageTagInput.classList.toggle('text-gray-400', isIos);
                if (isIos) packageTagInput.value = '';
            }
            // Quick filters depend on the platform (keywords per platform; iOS
            // has no tag).
            renderPackageQuickFilters();
        }

        function resetSdkCheckUiState(clearInput = false) {
            sdkCheckRunning = false;
            if (clearInput) sdkCheckClearPending = false;
            const sdkBtn = document.getElementById('startSdkCheckBtn');
            if (sdkBtn) sdkBtn.textContent = 'Start Checking';
            document.getElementById('sdkCheckTableBody')?.replaceChildren();
            const iosBody = document.getElementById('sdkCheckIosTableBody');
            if (iosBody) iosBody.innerHTML = '<tr><td class="py-2 px-4 text-sm text-gray-500 italic">iOS table ready. Device connection will be added in the next step.</td></tr>';
            if (clearInput) {
                const sdkInput = document.getElementById('sdkCheckInput');
                if (sdkInput) sdkInput.value = '';
                document.querySelectorAll('input[name="sdkCheckPreset"]').forEach(input => input.checked = false);
                const presetStatus = document.getElementById('sdkCheckPresetStatus');
                if (presetStatus) presetStatus.textContent = 'Chọn preset để tự nạp danh sách.';
            }
        }

        function resetRuntimeUiForPlatformSwitch() {
            resetSdkCheckUiState(true);
            if (typeof setPackagePauseState === 'function') setPackagePauseState(false);
            if (typeof closePackageStreamModal === 'function') closePackageStreamModal();
            if (typeof setPackageRunningState === 'function') setPackageRunningState(false);
            if (typeof resetPackageLogUiState === 'function') resetPackageLogUiState();
            if (typeof resetPriceRotationUiState === 'function') resetPriceRotationUiState();
            resetSelectedDeviceFilter();
            syncPlatformUi();
            resetDeviceStatusUi(activePlatform);
        }

        function renderInstallationIdPanel() {
            if (!installationIdGameEl || !installationIdValueEl) return;
            const packageId = installationIdState.package_id || '';
            const gameCode = installationIdState.game_code || '';
            const installationId = installationIdState.installation_id || '';
            installationIdGameEl.textContent = packageId ? `${gameCode || 'Unknown'} | ${packageId}` : '-';
            installationIdValueEl.value = installationId;
            installationIdValueEl.placeholder = installationId ? '' : '-';
            if (copyInstallationIdBtn) {
                copyInstallationIdBtn.disabled = !installationId;
                copyInstallationIdBtn.classList.toggle('opacity-50', !installationId);
                copyInstallationIdBtn.classList.toggle('cursor-not-allowed', !installationId);
            }
        }

        installationIdValueEl?.addEventListener('focus', () => {
            if (installationIdValueEl.value) installationIdValueEl.select();
        });

        copyInstallationIdBtn?.addEventListener('click', async () => {
            const installationId = installationIdState.installation_id || '';
            if (!installationId) return;
            const originalText = copyInstallationIdBtn.textContent;
            try {
                if (!await copyTextToClipboard(installationId)) {
                    throw new Error('clipboard_unavailable');
                }
                copyInstallationIdBtn.textContent = 'Copied';
            } catch (err) {
                alert('Copy failed: ' + err);
            }
            setTimeout(() => {
                copyInstallationIdBtn.textContent = originalText;
            }, 1200);
        });

        function setActivePlatform(platform, persist = true) {
            activePlatform = platform === 'ios' ? 'ios' : 'android';
            if (persist) localStorage.setItem('eventInspectorPlatform', activePlatform);
            if (platformBtn) platformBtn.textContent = `Platform: ${platformLabel(activePlatform)}`;
            document.getElementById('startPackageLogIosFullBtn')?.classList.toggle('hidden', activePlatform !== 'ios');
            document.getElementById('iosOsTraceToggle')?.classList.toggle('hidden', activePlatform !== 'ios');
            resetBrightSdkUiState();
            refreshConfigCheckForPlatform();
            resetRuntimeUiForPlatformSwitch();
            socket.emit('set_platform', { platform: activePlatform, reset: !!persist });
        }

        // The Default Config tab reads the sheet column of the active platform. Its code is
        // declared further down: during the first page setup it is not ready yet (skip).
        function refreshConfigCheckForPlatform() {
            try { configCheckOnTabShown(); } catch (error) { /* not initialised yet */ }
        }

        document.querySelectorAll('[data-platform-choice]').forEach(btn => {
            btn.addEventListener('click', () => {
                setActivePlatform(btn.getAttribute('data-platform-choice') || 'android');
                hidePlatformModal();
            });
        });

        platformBtn?.addEventListener('click', showPlatformModal);
        // The platform bootstrap calls several reset helpers whose state is
        // declared later in this script (package log, price rotation, and
        // Bright/SKAds).  Running it immediately leaves those `let` bindings
        // in the temporal dead zone and aborts the rest of the script.  Defer
        // bootstrap until the complete script has initialized so all platform
        // and device handlers are registered before the first reset.
        window.setTimeout(() => {
            if (activePlatform) setActivePlatform(activePlatform, false);
            else showPlatformModal();
        }, 0);

        // --- Tab Logic ---
        function setServicesCheckerStatus(message, state = 'idle') {
            const status = document.getElementById('servicesCheckerStatus');
            if (!status) return;
            status.textContent = message;
            status.className = state === 'error'
                ? 'text-sm text-red-700'
                : state === 'busy'
                    ? 'text-sm text-amber-700'
                    : 'text-sm text-slate-500';
        }

        function setServicesCheckerError(message = '') {
            const errorBox = document.getElementById('servicesCheckerError');
            if (!errorBox) return;
            errorBox.textContent = message;
            errorBox.classList.toggle('hidden', !message);
        }

        function showServicesCheckerFrame(url) {
            const frame = document.getElementById('servicesCheckerFrame');
            if (!frame) return;
            const theme = document.documentElement.classList.contains('dark') ? 'dark' : 'light';
            frame.src = `${url}/?eventinspector=${Date.now()}&theme=${theme}`;
            frame.dataset.started = 'true';
            frame.classList.remove('hidden');
        }

        async function openServicesChecker() {
            const frame = document.getElementById('servicesCheckerFrame');
            if (!frame) return;
            if (frame.dataset.started === 'true') return;

            setServicesCheckerError();
            setServicesCheckerStatus('Starting...', 'busy');
            try {
                const response = await fetch('/api/services-checker/start', { method: 'POST' });
                const data = await response.json();
                if (!response.ok || !data.ok || !data.url) {
                    throw new Error(data.error || 'services_checker_start_failed');
                }
                showServicesCheckerFrame(data.url);
                setServicesCheckerStatus('Ready.');
            } catch (error) {
                const message = error instanceof Error ? error.message : String(error);
                setServicesCheckerStatus('Services Checker unavailable.', 'error');
                setServicesCheckerError(`Unable to start Services Checker: ${message}`);
                frame.dataset.started = 'false';
            }
        }

        function switchTab(tabName) {
            currentTab = tabName;
            // Hide all contents with Safety Check
            ['tabContentLoadAds', 'tabContentLoadAdsExt', 'tabContentValidator', 'tabContentDefaultAdEvents', 'tabContentBrightSDK', 'tabContentSpecific', 'tabContentAdRevenue', 'tabContentCallbackAd', 'tabContentPriceRotation', 'tabContentSdkCheck', 'tabContentDefaultConfig', 'tabContentServicesChecker', 'tabContentPerformance', 'tabContentPackage'].forEach(id => {
                const el = document.getElementById(id);
                if (el) el.classList.add('hidden');
                else console.warn('Missing element ID:', id);
            });
            // Deactivate all buttons
            document.querySelectorAll('.tab-btn').forEach(btn => btn.classList.remove('active'));
            
            // Activate selected with Safety Check
            const contentEl = document.getElementById('tabContent' + tabName);
            if (contentEl) contentEl.classList.remove('hidden');
            
            const btnEl = document.getElementById('tabBtn' + tabName);
            if (btnEl) btnEl.classList.add('active');

            if (tabName === 'SdkCheck' || tabName === 'BrightSDK') loadSdkCheckPresetsFromGit();
            if (tabName === 'Specific' && specificLive) specificLive.onTabShown();
            if (tabName === 'Validator' && validatorLive) validatorLive.onTabShown();
            if (tabName === 'AdRevenue' && adRevenueLive) adRevenueLive.onTabShown();
            if (tabName === 'CallbackAd' && callbackLive) callbackLive.onTabShown();
            if (tabName === 'PriceRotation' && priceRotationLive) priceRotationLive.onTabShown();
            if (tabName === 'Performance') perfOnTabShown();
            if (tabName === 'LoadAds' && loadAdsLive) loadAdsLive.onTabShown();
            if (tabName === 'LoadAdsExt' && loadAdsExtLive) loadAdsExtLive.onTabShown();
            if (tabName === 'ServicesChecker') openServicesChecker();
            if (tabName === 'DefaultConfig') configCheckOnTabShown();
            if (['Validator', 'DefaultAdEvents', 'Specific', 'AdRevenue'].includes(tabName)) {
                // The profile is shared by all validation/revenue tabs. Sync
                // it on tab entry so a tab cannot keep a stale selector after
                // another tab changed the Default File.
                refreshProfiles().catch(() => {});
            }
            
            socket.emit('change_tab', { tab_name: tabName });
        }

        // --- Global Control Logic ---
        pauseBtn.addEventListener('click', () => {
            // Optimistic toggle for resizer usability
            const willPause = pauseBtn.textContent === 'Pause';
            setResizerEnabled(willPause);
            isPausedClient = willPause;
            socket.emit('toggle_pause');
        });
        clearAllBtn.addEventListener('click', () => {
            if (confirm('Are you sure you want to clear ALL logs?')) {
                resetSdkCheckUiState(true);
                sdkCheckClearPending = true;
                renderSdkCheckPresetOptions();
                resetBrightSdkUiState();
                resetPriceRotationUiState();
                socket.emit('clear_all_logs');
            }
        });

        restartAppBtn?.addEventListener('click', () => {
            if (restartAppBtn.disabled) return;
            const originalText = restartAppBtn.textContent;
            restartAppBtn.disabled = true;
            restartAppBtn.textContent = 'Checking...';
            fetch('/check_update', { method: 'POST' })
                .then(r => r.json())
                .then(data => {
                    if (data.status === 'updated') {
                        restartAppBtn.textContent = 'Restarting...';
                        return fetch('/restart_app', { method: 'POST' });
                    }
                    if (data.status === 'up_to_date') {
                        alert('Already up to date.');
                    } else if (data.error) {
                        alert('Update check failed: ' + data.error);
                    } else {
                        alert('Update check failed.');
                    }
                })
                .catch(err => {
                    alert('Update check failed: ' + err);
                })
                .finally(() => {
                    restartAppBtn.disabled = false;
                    restartAppBtn.textContent = originalText;
                });
        });

        const manualRestartBtn = document.getElementById('manualRestartBtn');
        manualRestartBtn?.addEventListener('click', () => {
            if (manualRestartBtn.disabled) return;
            const originalText = manualRestartBtn.textContent;
            manualRestartBtn.disabled = true;
            manualRestartBtn.textContent = 'Restarting...';
            fetch('/restart_app', { method: 'POST' })
                .then(async response => {
                    const data = await response.json().catch(() => ({}));
                    if (!response.ok || data.ok === false) {
                        throw new Error(data.error || `HTTP ${response.status}`);
                    }
                    if (data.mode === 'local_runtime_reset') {
                        window.location.reload();
                    }
                    return data;
                })
                .catch(err => {
                    alert('Restart failed: ' + err);
                })
                .finally(() => {
                    manualRestartBtn.disabled = false;
                    manualRestartBtn.textContent = originalText;
                });
        });
        
        // --- Recording Logic (Updated for separate tabs) ---
        function toggleRecord(tabName) {
            const btn = document.getElementById('btnRecord_' + tabName);
            const input = document.getElementById('sheetName_' + tabName);
            
            if (!btn.classList.contains('bg-red-600')) {
                const name = input.value.trim();
                socket.emit('toggle_record', { sheet_name: name, tab_name: tabName });
            } else { 
                socket.emit('toggle_record', { tab_name: tabName }); 
            }
        }

        function safeRecordSheetName(value) {
            const text = String(value || 'Running').trim();
            if (!text || text.length > 200 || /<!doctype|<html|<head/i.test(text)) {
                return 'Running';
            }
            return text;
        }

        socket.on('record_status', (s) => {
            // Update UI based on which tab triggered the status
            const tabName = s.tab_name;
            const btn = document.getElementById('btnRecord_' + tabName);
            if (btn) {
                if (s.is_recording) {
                    btn.textContent = 'Stop Recording: ' + safeRecordSheetName(s.current_sheet);
                    btn.className = 'bg-red-600 text-white font-bold py-2 px-4 rounded animate-record shadow-lg text-sm';
                } else {
                    btn.textContent = 'Start Record';
                    btn.className = 'bg-indigo-600 hover:bg-indigo-700 text-white font-bold py-2 px-4 rounded shadow text-sm';
                }
            }
        });

        let isPausedClient = false;
        function setResizerEnabled(enabled) {
            document.querySelectorAll('.resizer').forEach(r => {
                r.classList.toggle('disabled', !enabled);
                r.style.pointerEvents = enabled ? 'auto' : 'none';
            });
        }

        socket.on('pause_status', (data) => {
            isPausedClient = !!data.is_paused;
            if (data.is_paused) {
                pauseBtn.textContent = 'Resume';
                pauseBtn.classList.replace('bg-yellow-500', 'bg-blue-500');
            } else {
                pauseBtn.textContent = 'Pause';
                pauseBtn.classList.replace('bg-blue-500', 'bg-yellow-500');
            }
            setResizerEnabled(isPausedClient);
        });

        // --- Rendering Helpers ---
        // --- Default Config tab: RemoteConfig defaults in the game log vs the config sheet ---
        // The sheet column follows the Platform selected in EventInspector (activePlatform).
        const CONFIG_CHECK_NL = String.fromCharCode(10);
        const CONFIG_CHECK_BSL = String.fromCharCode(92);
        const CONFIG_CHECK_CLASS = {
            'MATCH': 'text-green-600', 'MATCH_SPLIT_ARTIFACT': 'text-green-500', 'PARTIAL_MATCH': 'text-teal-500', 'DIFF': 'text-red-600',
            'SHEET_JSON_INVALID': 'text-amber-600', 'MISSING_IN_BUILD': 'text-gray-500', 'EXTRA_IN_BUILD': 'text-gray-500',
        };
        const CONFIG_CHECK_PROBLEMS = new Set(['DIFF', 'SHEET_JSON_INVALID', 'MISSING_IN_BUILD', 'EXTRA_IN_BUILD']);
        let lastConfigCheckResult = null;
        const configCheckEsc = value => {
            const p = document.createElement('p');
            p.textContent = String(value == null ? '' : value);
            return p.innerHTML;
        };
        function configCheckPlatform() {
            return activePlatform === 'ios' ? 'ios' : 'android';
        }
        function configCheckOnTabShown() {
            const label = document.getElementById('configCheckPlatformLabel');
            if (label) label.textContent = configCheckPlatform() === 'ios' ? 'iOS' : 'Android';
            if (!lastConfigCheckResult || lastConfigCheckResult.platform === configCheckPlatform()) return;
            // The results were read from the other platform's column: check again with the
            // files still selected (now the new platform's column), or clear them.
            const logFile = document.getElementById('configCheckLogFile');
            const sheetFile = document.getElementById('configCheckSheetFile');
            const sheetText = document.getElementById('configCheckSheetText');
            const form = document.getElementById('configCheckForm');
            const canRerun = logFile && logFile.files.length
                && ((sheetFile && sheetFile.files.length) || (sheetText && sheetText.value.trim()));
            resetConfigCheck(false);
            if (canRerun && form) form.requestSubmit();
        }
        function resetConfigCheck(clearInputs) {
            lastConfigCheckResult = null;
            if (clearInputs) {
                const form = document.getElementById('configCheckForm');
                if (form) form.reset();
            }
            document.getElementById('configCheckResults')?.classList.add('hidden');
            const output = document.getElementById('configCheckOutput');
            if (output) output.innerHTML = '';
            const status = document.getElementById('configCheckStatus');
            if (status) status.textContent = '';
        }
        function configCheckVisibleRows() {
            const rows = (lastConfigCheckResult && lastConfigCheckResult.results) || [];
            const filter = document.getElementById('configCheckFilter')?.value || '';
            if (!filter) return rows;
            if (filter === 'problems') return rows.filter(row => CONFIG_CHECK_PROBLEMS.has(row.status));
            return rows.filter(row => row.status === filter);
        }
        function configCheckNotes(row) {
            const notes = [];
            if (row.from_android) notes.push('Ô iOS trống: dùng giá trị cột Android');
            if ((row.sheet_invisible || []).length) notes.push(`sheet có ký tự vô hình (${row.sheet_invisible.join(', ')}): đã bỏ qua rồi so`);
            if (row.sheet_escaped) notes.push(`sheet ghi dạng ${CONFIG_CHECK_BSL}" (copy từ log): đã bỏ dấu ${CONFIG_CHECK_BSL} rồi so`);
            if (row.split_in_log) notes.push('log bị cắt thành nhiều dòng, đã ghép lại');
            if (row.from_get) notes.push('dòng _LogConfigs bị iOS cắt: so bằng giá trị đầy đủ của dòng ->Get');
            if ((row.confirmed_by_get || []).length) notes.push(`mất dấu cách ở chỗ cắt dòng log (${row.confirmed_by_get.join(', ')}), dòng ->Get vẫn có nên không tính là lỗi`);
            if ((row.space_lost_at_cut || []).length) notes.push(`mất dấu cách ở chỗ cắt dòng log (${row.space_lost_at_cut.join(', ')}), không tính là lỗi`);
            if (row.remote_empty === false) notes.push('có remote value: game có thể không dùng default này');
            return notes;
        }
        function renderConfigCheck() {
            const data = lastConfigCheckResult;
            if (!data) return;
            const counts = {};
            (data.results || []).forEach(row => { counts[row.status] = (counts[row.status] || 0) + 1; });
            document.getElementById('configCheckSummary').innerHTML =
                `<strong>${data.platform === 'ios' ? 'iOS' : 'Android'}</strong> · log: ${configCheckEsc(data.log_filename)} (${data.log_count} configs) · sheet: ${configCheckEsc(data.sheet_name)} (${data.sheet_count} configs, column ${configCheckEsc(data.sheet_column)})` +
                (data.fallback_count ? ` · ${data.fallback_count} iOS cells empty: Android value used` : '') + '<br>' +
                Object.keys(CONFIG_CHECK_CLASS).map(status => `<span class="font-semibold ${CONFIG_CHECK_CLASS[status]}">${status} ${counts[status] || 0}</span>`).join(' · ');
            const output = document.getElementById('configCheckOutput');
            const rows = configCheckVisibleRows();
            if (!rows.length) {
                output.innerHTML = '<p class="text-sm text-gray-600">No config with this status.</p>';
                return;
            }
            output.innerHTML = '<table class="min-w-full text-sm"><thead><tr class="border-b">' +
                '<th class="text-left p-2">#</th><th class="text-left p-2">Config</th><th class="text-left p-2">Status</th>' +
                '<th class="text-left p-2">Details</th><th class="text-left p-2"></th></tr></thead><tbody>' +
                rows.map(row => {
                    const index = data.results.indexOf(row);
                    const notes = configCheckNotes(row);
                    const detail = row.detail || [];
                    // One finding: show the sentence itself. Several: a count, open for the list.
                    const isDiffList = (row.status === 'DIFF' && !row.truncated_in_log) || row.status === 'MATCH_SPLIT_ARTIFACT';
                    let detailHtml = '';
                    if (detail.length === 1) {
                        detailHtml = `<div class="whitespace-pre-wrap">${configCheckEsc(detail[0])}</div>`;
                    } else if (detail.length > 1) {
                        const head = isDiffList ? `${detail.length} chỗ khác` : configCheckEsc(String(detail[0]).slice(0, 160));
                        const list = isDiffList ? detail : detail.slice(1);
                        detailHtml = `<details><summary class="cursor-pointer">${head}</summary><pre class="whitespace-pre-wrap text-xs mt-1">${configCheckEsc(list.join(CONFIG_CHECK_NL))}</pre></details>`;
                    }
                    const download = row.has_log_json
                        ? `<button type="button" class="text-xs font-semibold py-1 px-2 rounded-md border border-slate-300 bg-white text-slate-700 hover:bg-slate-100" data-config-download="${index}">Download JSON from build</button>` : '';
                    return `<tr class="border-b align-top" data-status="${configCheckEsc(row.status)}"><td class="p-2">${index + 1}</td>` +
                        `<td class="p-2 font-mono">${configCheckEsc(row.key)}</td>` +
                        `<td class="p-2 font-semibold ${CONFIG_CHECK_CLASS[row.status] || ''}">${configCheckEsc(row.status)}${row.fixed_matches ? '<div class="text-xs font-normal text-green-600">nội dung khớp build</div>' : ''}</td>` +
                        `<td class="p-2">${detailHtml}${notes.length ? `<div class="text-xs text-gray-500">${configCheckEsc(notes.join('; '))}</div>` : ''}</td>` +
                        `<td class="p-2">${download}</td></tr>`;
                }).join('') + '</tbody></table>';
        }
        async function configCheckSave(name, text, type) {
            const status = document.getElementById('configCheckStatus');
            if (packageNativeFileDialog) {
                // Desktop app (Qt WebEngine on Windows ignores <a download>): the server
                // opens the native Save dialog in Downloads and writes the file.
                try {
                    const response = await fetch('/api/config-check/save-file', {
                        method: 'POST',
                        headers: { 'Content-Type': 'application/json' },
                        body: JSON.stringify({ filename: name, content: text }),
                    });
                    const data = await response.json();
                    if (status && !data.cancelled) status.textContent = data.ok ? `Saved ${data.path}` : `Could not save: ${data.error || 'error'}`;
                } catch (error) {
                    if (status) status.textContent = 'Could not save: ' + String(error);
                }
                return;
            }
            const blob = new Blob([text], { type });
            const link = document.createElement('a');
            link.href = URL.createObjectURL(blob);
            link.download = name;
            document.body.appendChild(link);
            link.click();
            setTimeout(() => { URL.revokeObjectURL(link.href); link.remove(); }, 1000);
        }
        document.getElementById('configCheckOutput')?.addEventListener('click', async (event) => {
            const button = event.target.closest('[data-config-download]');
            if (!button || !lastConfigCheckResult) return;
            const row = lastConfigCheckResult.results[Number(button.dataset.configDownload)];
            if (!row) return;
            // The build's value is fetched only on request (it can hold api keys).
            const formData = new FormData();
            formData.append('token', lastConfigCheckResult.token);
            formData.append('key', row.key);
            const status = document.getElementById('configCheckStatus');
            try {
                const response = await fetch('/api/config-check/log-json', { method: 'POST', body: formData });
                const data = await response.json();
                if (!data.success) { if (status) status.textContent = data.error || 'Download failed'; return; }
                configCheckSave(`${row.key}.json`, data.json, 'application/json');
            } catch (error) {
                if (status) status.textContent = 'Download failed: ' + String(error);
            }
        });
        document.getElementById('configCheckFilter')?.addEventListener('change', renderConfigCheck);
        document.getElementById('configCheckExportBtn')?.addEventListener('click', () => {
            if (!lastConfigCheckResult) return;
            const cell = value => '"' + String(value == null ? '' : value).split('"').join('""') + '"';
            const lines = [['#', 'Config', 'Status', 'Details', 'Notes'].map(cell).join(',')];
            lastConfigCheckResult.results.forEach((row, index) => {
                lines.push([index + 1, row.key, row.status, (row.detail || []).join(' | '), configCheckNotes(row).join('; ')].map(cell).join(','));
            });
            configCheckSave(`default_config_${lastConfigCheckResult.platform}.csv`, String.fromCharCode(65279) + lines.join(CONFIG_CHECK_NL), 'text/csv');
        });
        document.getElementById('configCheckResetBtn')?.addEventListener('click', () => resetConfigCheck(true));
        // One file per box, and only its own type: the game log is a .log, the sheet a .csv.
        // The desktop file dialog may still allow "All files", so check the picked name too.
        function configCheckFileTypeError(input) {
            const ext = input?.dataset?.configCheckExt;
            if (!ext || !input.files.length) return '';
            if (input.files.length > 1) return 'Chọn 1 file thôi.';
            const name = input.files[0].name || '';
            if (!name.toLowerCase().endsWith(ext)) {
                return input.id === 'configCheckLogFile'
                    ? `Game log chỉ nhận file .log (đã chọn: ${name}).`
                    : `Config sheet chỉ nhận file .csv (đã chọn: ${name}).`;
            }
            return '';
        }
        document.querySelectorAll('#configCheckForm input[data-config-check-ext]').forEach(input => {
            input.addEventListener('change', () => {
                const error = configCheckFileTypeError(input);
                const status = document.getElementById('configCheckStatus');
                if (error) {
                    input.value = '';
                    if (status) status.textContent = error;
                } else if (status && /^(Game log|Config sheet) chỉ nhận|^Chọn 1 file/.test(status.textContent)) {
                    status.textContent = '';
                }
            });
        });
        document.getElementById('configCheckForm')?.addEventListener('submit', async (event) => {
            event.preventDefault();
            const form = event.target;
            const status = document.getElementById('configCheckStatus');
            const formData = new FormData(form);
            formData.set('platform', configCheckPlatform());
            const sheetFile = document.getElementById('configCheckSheetFile');
            const typeError = configCheckFileTypeError(document.getElementById('configCheckLogFile'))
                || configCheckFileTypeError(sheetFile);
            if (typeError) {
                status.textContent = typeError;
                return;
            }
            if (!(sheetFile && sheetFile.files.length) && !String(formData.get('sheet_text') || '').trim()) {
                status.textContent = 'Select the sheet file (.csv) or paste the sheet.';
                return;
            }
            const button = document.getElementById('configCheckRunBtn');
            button.disabled = true;
            status.textContent = 'Checking...';
            try {
                const response = await fetch('/api/config-check', { method: 'POST', body: formData });
                const data = await response.json();
                if (!data.success) {
                    status.textContent = data.error || 'Config check failed';
                    return;
                }
                status.textContent = '';
                lastConfigCheckResult = data;
                document.getElementById('configCheckResults').classList.remove('hidden');
                renderConfigCheck();
            } catch (error) {
                status.textContent = 'Config check failed: ' + String(error);
            } finally {
                button.disabled = false;
            }
        });

        function escapeHTML(str) {
            if (!str) return '';
            const p = document.createElement("p");
            p.textContent = str;
            return p.innerHTML.replace(/  /g, ' &nbsp;');
        }
        
        // FIX: Better attribute escaping for JSON buttons
        function escapeAttribute(str) {
            if (!str) return '{}';
            // Replace single quotes with HTML entity to prevent breaking the attribute
            return str.replace(/'/g, '&#39;');
        }

        function logRecordKey(record) {
            const device = String(record?.device_id || '').trim();
            const raw = String(record?.raw_log ?? record?.log ?? '').trim();
            // `repeat` (2, 3...): the same record printed again by an iPhone.
            if (raw) return `${device}||${record?.repeat || 1}||${raw}`;
            return `${device}||${JSON.stringify(record || {})}`;
        }

        function dedupeLogRecords(records) {
            const seen = new Set();
            return (Array.isArray(records) ? records : []).filter(record => {
                const key = logRecordKey(record);
                if (seen.has(key)) return false;
                seen.add(key);
                return true;
            });
        }

        function renderSimpleTable(id, data) {
            const tbody = document.getElementById(id);
            if (!tbody) return;
            const uniqueData = dedupeLogRecords(data);
            const filtered = (selectedDevice === 'all') ? uniqueData : uniqueData.filter(e => e.device_id === selectedDevice);
            
            const useProvider = id === 'loadAdsTableBody' || id === 'loadAdsExtTableBody';
            const useAdNetwork = id === 'loadAdsExtTableBody';
            const columnCount = useProvider ? 5 : 4;
            if (filtered.length === 0) {
                 tbody.innerHTML = `<tr><td colspan="${columnCount}" class="text-center py-4 text-gray-400">Waiting for recording...</td></tr>`;
                 return;
            }

            tbody.innerHTML = filtered.map(e => `
                <tr class="hover:bg-gray-50 border-b text-sm">
                    <td class="py-2 px-2 text-purple-700 text-sm font-medium whitespace-nowrap">${escapeHTML(e.device_name || '')}</td>
                    ${useProvider ? `<td class="py-2 px-2 text-orange-600 text-sm font-medium whitespace-nowrap">${escapeHTML(e.provider || (useAdNetwork ? 'Unknown' : ''))}</td>` : ''}
                    <td class="py-2 px-2 text-blue-600 text-sm font-medium whitespace-nowrap">${escapeHTML(useAdNetwork ? (e.ad_network || e.ad_source || '') : (e.ad_source || e.ad_network || ''))}</td>
                    <td class="py-2 px-2 text-green-600 text-sm font-medium whitespace-nowrap">${escapeHTML(e.ad_format || '')}</td>
                    <td class="py-2 px-3 log-cell text-xs font-normal text-gray-600">${escapeHTML(e.raw_log || '')}</td>
                </tr>
            `).join('');
        }

        // Load Ads / Load Ads Ext as live tables.  The row and placeholder
        // templates below are the ones renderSimpleTable uses, so the HTML of a
        // full render and of appended rows is identical.
        let lastLoadAdsData = [];
        let lastLoadAdsExtData = [];
        function simpleTableRowHtml(id) {
            const useProvider = id === 'loadAdsTableBody' || id === 'loadAdsExtTableBody';
            const useAdNetwork = id === 'loadAdsExtTableBody';
            return e => `
                <tr class="hover:bg-gray-50 border-b text-sm">
                    <td class="py-2 px-2 text-purple-700 text-sm font-medium whitespace-nowrap">${escapeHTML(e.device_name || '')}</td>
                    ${useProvider ? `<td class="py-2 px-2 text-orange-600 text-sm font-medium whitespace-nowrap">${escapeHTML(e.provider || (useAdNetwork ? 'Unknown' : ''))}</td>` : ''}
                    <td class="py-2 px-2 text-blue-600 text-sm font-medium whitespace-nowrap">${escapeHTML(useAdNetwork ? (e.ad_network || e.ad_source || '') : (e.ad_source || e.ad_network || ''))}</td>
                    <td class="py-2 px-2 text-green-600 text-sm font-medium whitespace-nowrap">${escapeHTML(e.ad_format || '')}</td>
                    <td class="py-2 px-3 log-cell text-xs font-normal text-gray-600">${escapeHTML(e.raw_log || '')}</td>
                </tr>
            `;
        }
        function simpleTableEmptyHtml(id) {
            const useProvider = id === 'loadAdsTableBody' || id === 'loadAdsExtTableBody';
            const columnCount = useProvider ? 5 : 4;
            return `<tr><td colspan="${columnCount}" class="text-center py-4 text-gray-400">Waiting for recording...</td></tr>`;
        }
        function simpleTableLive(id, tabContentId, getRows, setRows) {
            return createLiveTable({
                tbodyId: id,
                tabContentId,
                emptyHtml: () => simpleTableEmptyHtml(id),
                getRows,
                setRows,
                rowHtml: simpleTableRowHtml(id),
                makeFilter: () => (e => selectedDevice === 'all' || e.device_id === selectedDevice),
            });
        }
        var loadAdsLive = simpleTableLive('loadAdsTableBody', 'tabContentLoadAds', () => lastLoadAdsData, rows => { lastLoadAdsData = rows; });
        var loadAdsExtLive = simpleTableLive('loadAdsExtTableBody', 'tabContentLoadAdsExt', () => lastLoadAdsExtData, rows => { lastLoadAdsExtData = rows; });

        let validator_results_cache = [];
        let defaultEventNames = {{ default_event_names | tojson }};
        let defaultEventStatusEls = {};
        let currentProfileName = {{ current_profile_name | tojson }};
        let currentProfileRevision = {{ profile_revision | tojson }};
        let profileRefreshRequestId = 0;
        let defaultAdEventData = {{ default_ad_event_data | tojson }};

        function defaultAdEventHitKey(adFormat, provider, eventName) {
            return [adFormat, provider, String(eventName || '').trim().toLowerCase()].join('|');
        }

        function defaultAdEventSimpleHitKey(category, provider, eventName) {
            return [category, provider, String(eventName || '').trim().toLowerCase()].join('|');
        }

        function renderDefaultAdEventMatrix() {
            const container = document.getElementById('defaultAdEventMatrix');
            if (!container) return;
            const data = defaultAdEventData || {};
            const providers = Array.isArray(data.providers) ? data.providers : [];
            const formats = Array.isArray(data.formats) ? data.formats : [];
            const simpleCategories = Array.isArray(data.simple_categories) ? data.simple_categories : [];
            const hits = new Set(
                (Array.isArray(data.hits) ? data.hits : [])
                    .filter(hit => selectedDevice === 'all' || hit.device_id === selectedDevice)
                    .map(hit => defaultAdEventHitKey(hit.ad_format, hit.provider, hit.event_name))
            );
            const simpleHits = new Set(
                (Array.isArray(data.simple_hits) ? data.simple_hits : [])
                    .filter(hit => selectedDevice === 'all' || hit.device_id === selectedDevice)
                    .map(hit => defaultAdEventSimpleHitKey(hit.category, hit.provider, hit.event_name))
            );

            const hasFormats = formats.some(section => Array.isArray(section.events) && section.events.length);
            const hasSimpleCategories = simpleCategories.some(section => Array.isArray(section.events) && section.events.length);
            if (!hasFormats && !hasSimpleCategories) {
                container.innerHTML = '<div class="bg-white rounded-xl shadow-md p-4 text-sm text-gray-400">No default ad events configured</div>';
                return;
            }

            const coverageFor = (section, providerKey) => {
                const events = Array.isArray(section.events) ? section.events : [];
                const configured = events.filter(event => (event.providers || []).includes(providerKey));
                const checked = configured.filter(event => hits.has(defaultAdEventHitKey(section.key, providerKey, event.name)));
                return {checked: checked.length, total: configured.length};
            };
            const totalCoverageFor = (providerKey) => formats.reduce((summary, section) => {
                const current = coverageFor(section, providerKey);
                summary.checked += current.checked;
                summary.total += current.total;
                return summary;
            }, {checked: 0, total: 0});
            const summaryCards = providers.map(provider => {
                const summary = totalCoverageFor(provider.key);
                return `<div class="rounded-lg border border-slate-200 bg-slate-50 px-3 py-2 min-w-[150px]">
                    <div class="text-xs font-semibold text-slate-600">${escapeHTML(provider.label || provider.key || '')}</div>
                    <div class="text-lg font-bold ${summary.checked ? 'text-green-600' : 'text-slate-500'}">${summary.checked}/${summary.total}</div>
                    <div class="text-[11px] text-slate-500">matched events</div>
                </div>`;
            }).join('');
            const sections = formats.map(section => {
                const events = Array.isArray(section.events) ? section.events : [];
                if (!events.length) return '';
                const rows = events.map(event => {
                    const configuredProviders = new Set(event.providers || []);
                    return `<tr class="border-b last:border-b-0 hover:bg-gray-50">
                        <td class="py-2 px-3 text-sm font-semibold text-gray-800 whitespace-nowrap">${escapeHTML(event.name || '')}</td>
                        ${providers.map(provider => {
                            const configured = configuredProviders.has(provider.key);
                            const checked = configured && hits.has(defaultAdEventHitKey(section.key, provider.key, event.name));
                            return `<td class="py-2 px-3 text-center text-lg ${checked ? 'text-green-600 font-bold' : 'text-gray-300'}">${checked ? '✓' : ''}</td>`;
                        }).join('')}
                    </tr>`;
                }).join('');
                const sectionCoverage = providers.map(provider => {
                    const summary = coverageFor(section, provider.key);
                    return `<span class="text-[10px] font-normal text-slate-500">${summary.checked}/${summary.total}</span>`;
                });
                return `<section class="bg-white rounded-xl shadow-md p-4">
                    <h3 class="text-base font-bold text-gray-800 mb-3">${escapeHTML(section.label || section.key || '')}</h3>
                    <div class="overflow-x-auto">
                        <table class="min-w-full bg-white">
                            <thead class="bg-gray-50">
                                <tr>
                                    <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Event</th>
                                    ${providers.map((provider, index) => `<th class="text-center text-sm font-semibold text-gray-600 py-2 px-3 border-b">${escapeHTML(provider.label || provider.key || '')}<br>${sectionCoverage[index]}</th>`).join('')}
                                </tr>
                            </thead>
                            <tbody>${rows}</tbody>
                        </table>
                    </div>
                </section>`;
            }).join('');
            const simpleSummaryCards = simpleCategories.reduce((html, category) => {
                const providersForCategory = Array.isArray(category.providers) ? category.providers : [];
                const events = Array.isArray(category.events) ? category.events : [];
                const cards = providersForCategory.map(provider => {
                    const configured = events.filter(event => (event.providers || []).includes(provider.key));
                    const checked = configured.filter(event => simpleHits.has(defaultAdEventSimpleHitKey(category.key, provider.key, event.name)));
                    return `<div class="rounded-lg border border-slate-200 bg-slate-50 px-3 py-2 min-w-[150px]">
                        <div class="text-xs font-semibold text-slate-600">${escapeHTML(provider.label || provider.key || '')}</div>
                        <div class="text-lg font-bold ${checked.length ? 'text-green-600' : 'text-slate-500'}">${checked.length}/${configured.length}</div>
                        <div class="text-[11px] text-slate-500">matched events</div>
                    </div>`;
                }).join('');
                return html + cards;
            }, '');
            // Simple providers are intentionally rendered as separate blocks.
            // Their workbook sheets contain one event list per platform, so a
            // shared category table would incorrectly mix unrelated events.
            const simpleSections = simpleCategories.reduce((html, category) => {
                const categoryProviders = Array.isArray(category.providers) ? category.providers : [];
                const events = Array.isArray(category.events) ? category.events : [];
                const providerBlocks = categoryProviders.map(provider => {
                    const configuredEvents = events.filter(event => (event.providers || []).includes(provider.key));
                    if (!configuredEvents.length) return '';
                    const checkedCount = configuredEvents.filter(event => simpleHits.has(defaultAdEventSimpleHitKey(category.key, provider.key, event.name))).length;
                    const rows = configuredEvents.map(event => {
                        const checked = simpleHits.has(defaultAdEventSimpleHitKey(category.key, provider.key, event.name));
                        return `<tr class="border-b last:border-b-0 hover:bg-gray-50">
                            <td class="py-2 px-3 text-sm font-semibold text-gray-800 whitespace-nowrap">${escapeHTML(event.name || '')}</td>
                            <td class="py-2 px-3 text-center text-lg ${checked ? 'text-green-600 font-bold' : 'text-gray-300'}">${checked ? '✓' : ''}</td>
                        </tr>`;
                    }).join('');
                    return `<section class="bg-white rounded-xl shadow-md p-4">
                        <h3 class="text-base font-bold text-gray-800 mb-3">${escapeHTML(provider.label || provider.key || '')}</h3>
                        <div class="overflow-x-auto">
                            <table class="min-w-full bg-white">
                                <thead class="bg-gray-50">
                                    <tr>
                                        <th class="text-left text-sm font-semibold text-gray-600 py-2 px-3 border-b">Event</th>
                                        <th class="text-center text-sm font-semibold text-gray-600 py-2 px-3 border-b">${escapeHTML(provider.label || provider.key || '')}<br><span class="text-[10px] font-normal">${checkedCount}/${configuredEvents.length}</span></th>
                                    </tr>
                                </thead>
                                <tbody>${rows}</tbody>
                            </table>
                        </div>
                    </section>`;
                }).join('');
                return html + providerBlocks;
            }, '');
            container.innerHTML = `<div class="flex flex-wrap gap-3">${summaryCards}${simpleSummaryCards}</div>${sections}${simpleSections}`;
        }

        function updateProfileStatus(payload) {
            const gameEl = document.getElementById('profileGameText');
            if (gameEl) {
                gameEl.textContent = payload.game_name || 'Unknown';
            }
        }

        function brightSkadPresetEntries() {
            return Object.entries(sdkCheckPresets || {})
                .filter(([, preset]) => {
                    if (!preset || !preset.bright) return false;
                    return preset.platform === 'ios' || preset.platform === 'all';
                });
        }

        function updateBrightSkadPresetStatus() {
            const select = document.getElementById('brightSkadPresetSelect');
            const status = document.getElementById('brightSkadPresetStatus');
            if (!select || !status) return;
            const name = select.value || '';
            const bright = sdkCheckPresets?.[name]?.bright;
            if (!name || !bright) {
                status.textContent = 'Chưa có preset Bright/SKAds.';
                return;
            }
            const identifiers = Array.isArray(bright.skadnetwork_identifiers) ? bright.skadnetwork_identifiers : [];
            status.textContent = `${name}: BrightData ${bright.version || 'Not set'} · ${identifiers.length} SKAdNetwork entries`;
        }

        function renderBrightSkadPresetOptions() {
            const select = document.getElementById('brightSkadPresetSelect');
            if (!select) return;
            const entries = brightSkadPresetEntries();
            const current = select.value || '';
            const defaultName = entries.some(([name]) => name === 'C-192-iOS')
                ? 'C-192-iOS'
                : (entries[0]?.[0] || '');
            select.innerHTML = entries.length
                ? entries.map(([name, preset]) => {
                    const count = Array.isArray(preset?.bright?.skadnetwork_identifiers)
                        ? preset.bright.skadnetwork_identifiers.length
                        : 0;
                    return `<option value="${escapeAttribute(name)}">${escapeHTML(name)} · ${count} SKAdNetwork</option>`;
                }).join('')
                : '<option value="">No Bright/SKAds preset</option>';
            const available = entries.map(([name]) => name);
            select.value = available.includes(current) ? current : defaultName;
            select.disabled = entries.length === 0;
            updateBrightSkadPresetStatus();
            if (brightSkadLastPayload && select.value) {
                renderBrightSkadComparison(buildBrightSkadComparison(brightSkadLastPayload, select.value));
            }
        }

        function buildBrightSkadComparison(payload, presetName) {
            const bright = sdkCheckPresets?.[presetName]?.bright;
            if (!bright) {
                return {preset_name: presetName || '', rows: [], extra_identifiers: [], passed_count: 0, total_count: 0};
            }
            const expectedVersion = String(bright.version || '').trim();
            const expectedIdentifiers = [];
            const expectedKeys = new Set();
            (Array.isArray(bright.skadnetwork_identifiers) ? bright.skadnetwork_identifiers : []).forEach(value => {
                const identifier = String(value || '').trim();
                const key = identifier.toLowerCase();
                if (!identifier || expectedKeys.has(key)) return;
                expectedKeys.add(key);
                expectedIdentifiers.push(identifier);
            });
            const rawVersion = String(payload?.brightsdk_version || '').trim();
            const actualVersion = rawVersion.toLowerCase() === 'not found' ? '' : rawVersion;
            const actualIdentifiers = [];
            const actualKeys = new Set();
            (Array.isArray(payload?.skadnetwork_identifiers) ? payload.skadnetwork_identifiers : []).forEach(value => {
                const identifier = String(value || '').trim();
                const key = identifier.toLowerCase();
                if (!identifier || actualKeys.has(key)) return;
                actualKeys.add(key);
                actualIdentifiers.push(identifier);
            });
            const rows = [];
            if (expectedVersion) {
                // A preset "NOT FOUND" means the build must not contain BrightData.
                const wantedVersion = expectedVersion.toLowerCase() === 'not found' ? '' : expectedVersion;
                rows.push({
                    kind: 'BrightData',
                    label: 'BrightData',
                    actual: actualVersion || 'NOT FOUND',
                    expected: expectedVersion,
                    status: actualVersion === wantedVersion ? 'PASSED' : (actualVersion ? 'FAILED' : 'MISSING'),
                });
            }
            expectedIdentifiers.forEach(identifier => {
                const found = actualKeys.has(identifier.toLowerCase());
                rows.push({
                    kind: 'SKAdNetwork',
                    label: identifier,
                    actual: found ? identifier : 'NOT FOUND',
                    expected: identifier,
                    status: found ? 'PASSED' : 'MISSING',
                });
            });
            const extraIdentifiers = actualIdentifiers.filter(identifier => !expectedKeys.has(identifier.toLowerCase()));
            // In the IPA but not in the preset: listed first, outside the PASSED count.
            const strangeRows = extraIdentifiers.map(identifier => ({
                kind: 'SKAdNetwork', label: identifier, actual: identifier, expected: 'NOT IN PRESET', status: 'STRANGE',
            }));
            return {
                preset_name: presetName || '',
                rows: strangeRows.concat(rows),
                extra_identifiers: extraIdentifiers,
                expected_identifier_count: expectedIdentifiers.length,
                actual_identifier_count: actualIdentifiers.length,
                passed_count: rows.filter(row => row.status === 'PASSED').length,
                total_count: rows.length,
            };
        }

        let brightSkadLastCompare = null;
        document.getElementById('brightSkadNotPassedOnly')?.addEventListener('change', () => {
            renderBrightSkadComparison(brightSkadLastCompare);
            document.getElementById('brightSkadCompareScroll').scrollTop = 0;
        });
        function renderBrightSkadComparison(compare) {
            brightSkadLastCompare = compare;
            const body = document.getElementById('brightSkadCompareBody');
            const summary = document.getElementById('brightSkadCompareSummary');
            const warning = document.getElementById('brightSkadExtraWarning');
            if (!body || !summary || !warning) return;
            const rows = Array.isArray(compare?.rows) ? compare.rows : [];
            if (!rows.length) {
                body.innerHTML = '<tr><td colspan="4" class="py-3 px-3 text-center text-slate-500 italic">Chưa có preset/IPA để compare.</td></tr>';
                summary.textContent = 'Upload IPA để bắt đầu compare.';
                warning.classList.add('hidden');
                warning.innerHTML = '';
                return;
            }
            const passedCount = Number.isFinite(compare.passed_count)
                ? compare.passed_count
                : rows.filter(row => row.status === 'PASSED').length;
            const strangeCount = rows.filter(row => row.status === 'STRANGE').length;
            summary.textContent = `${passedCount}/${rows.length - strangeCount} PASSED${strangeCount ? ` · ${strangeCount} STRANGE` : ''} · ${compare.preset_name || 'Bright/SKAds preset'}`;
            // The filter only hides rows; the summary always counts the whole list.
            const notPassedOnly = !!document.getElementById('brightSkadNotPassedOnly')?.checked;
            const shownRows = notPassedOnly ? rows.filter(row => String(row.status || 'MISSING').toUpperCase() !== 'PASSED') : rows;
            body.innerHTML = !shownRows.length
                ? '<tr><td colspan="4" class="py-3 px-3 text-center text-green-600 font-semibold">Tất cả đều PASSED.</td></tr>'
                : shownRows.map(row => {
                const status = String(row.status || 'MISSING').toUpperCase();
                const passed = status === 'PASSED';
                const failed = status === 'FAILED';
                const strange = status === 'STRANGE';
                const statusClass = passed ? 'text-green-600' : (failed ? 'text-red-600' : (strange ? 'text-purple-700' : 'text-amber-700'));
                const statusIcon = passed ? '✓' : (failed ? '✕' : (strange ? '?' : '—'));
                return `<tr class="border-b last:border-b-0 hover:bg-gray-50">
                    <td class="py-2 px-3 text-center font-semibold ${statusClass}" title="${escapeHTML(status)}">${statusIcon} <span class="text-[10px]">${escapeHTML(status)}</span></td>
                    <td class="py-2 px-3 font-semibold text-slate-800 break-all">${escapeHTML(row.label || row.kind || '')}</td>
                    <td class="py-2 px-3 font-mono text-slate-700 break-all">${escapeHTML(row.actual || '')}</td>
                    <td class="py-2 px-3 font-mono text-slate-700 break-all">${escapeHTML(row.expected || '')}</td>
                </tr>`;
            }).join('');
            const extras = Array.isArray(compare.extra_identifiers) ? compare.extra_identifiers : [];
            if (!extras.length) {
                warning.classList.add('hidden');
                warning.innerHTML = '';
            } else {
                warning.classList.remove('hidden');
                warning.innerHTML = `<div class="font-semibold">Warning: ${extras.length} identifier(s) có trong IPA nhưng không có trong preset (các dòng STRANGE ở đầu bảng).</div>`;
            }
        }

        function resetBrightSdkUiState() {
            brightSkadLastPayload = null;
            const appNameEl = document.getElementById('brightSdkAppNameValue');
            if (appNameEl) appNameEl.textContent = 'Not Found';
            const versionEl = document.getElementById('brightSdkVersionValue');
            if (versionEl) versionEl.textContent = 'Not Found';
            renderBrightSkadComparison({rows: [], extra_identifiers: []});
            const inputEl = document.getElementById('brightSdkFileInput');
            if (inputEl) inputEl.value = '';
        }

        function renderProfileOptions(payload) {
            if (!payload || typeof payload !== 'object') return;
            const incomingRevision = Number(payload.profile_revision);
            if (Number.isFinite(incomingRevision) && incomingRevision < currentProfileRevision) {
                return;
            }
            if (Number.isFinite(incomingRevision)) {
                currentProfileRevision = incomingRevision;
            }
            const profiles = Array.isArray(payload.profiles) ? payload.profiles : [];
            const selectedProfile = payload.current_profile || '';
            [document.getElementById('profileSelect'), document.getElementById('adRevenueProfileSelect'), document.getElementById('defaultAdEventProfileSelect')].forEach(select => {
                if (!select) return;
                select.innerHTML = profiles.length
                    ? profiles.map(name => `<option value="${escapeAttribute(name)}">${escapeHTML(name)}</option>`).join('')
                    : '<option value="">No profiles</option>';
                // Keep one canonical selection across every tab. Setting the
                // property (rather than relying only on the selected HTML
                // attribute) also handles selectors populated after the user
                // switched tabs.
                select.value = selectedProfile;
                select.disabled = profiles.length === 0;
            });
            currentProfileName = selectedProfile;
            defaultEventNames = payload.default_event_names || [];
            defaultAdEventData = payload.default_ad_event_data || {providers: [], formats: [], hits: [], simple_categories: [], simple_hits: []};
            renderDefaultEventStatusList();
            updateDefaultEventStatus(validator_results_cache);
            renderDefaultAdEventMatrix();
            updateProfileStatus(payload);
            const adRevenueGameEl = document.getElementById('adRevenueProfileGameText');
            if (adRevenueGameEl) {
                adRevenueGameEl.textContent = payload.game_name || 'Unknown';
            }
            const defaultAdEventGameEl = document.getElementById('defaultAdEventProfileGameText');
            if (defaultAdEventGameEl) {
                defaultAdEventGameEl.textContent = payload.game_name || 'Unknown';
            }
        }

        async function refreshProfiles() {
            const requestId = ++profileRefreshRequestId;
            const res = await fetch(`/api/profiles?ts=${Date.now()}-${requestId}`, { cache: 'no-store' });
            const payload = await res.json();
            if (requestId !== profileRefreshRequestId) return payload;
            renderProfileOptions(payload);
            return payload;
        }

        function renderDefaultEventStatusList() {
            const container = document.getElementById('defaultEventStatusList');
            if (!container) return;
            if (!defaultEventNames || defaultEventNames.length === 0) {
                container.innerHTML = '<div class="text-gray-400">No default events</div>';
                return;
            }
            container.innerHTML = defaultEventNames.map(name => `
                <div class="default-event-item inline-flex items-center gap-1.5 px-2 py-1 rounded-md border border-gray-200 bg-white cursor-pointer hover:bg-gray-50"
                     data-event-name="${escapeAttribute(name)}" title="Click to filter by this event">
                    <span class="event-status-icon text-gray-400 font-bold w-4 text-center" data-event="${name}" title="checking">...</span>
                    <span class="truncate max-w-[180px] text-xs font-medium text-gray-700" title="${escapeHTML(name)}">${escapeHTML(name)}</span>
                </div>
            `).join('');
            defaultEventStatusEls = {};
            container.querySelectorAll('.event-status-icon').forEach(el => {
                defaultEventStatusEls[el.dataset.event] = el;
            });
        }

        function updateDefaultEventStatus(results) {
            if (!defaultEventNames || defaultEventNames.length === 0) return;
            const statusMap = {};
            defaultEventNames.forEach(n => { statusMap[n] = 'pending'; });
            results.forEach(r => {
                if (!statusMap.hasOwnProperty(r.event_name)) return;
                if (r.status === 'FAILED') statusMap[r.event_name] = 'failed';
                else if (r.status === 'PASSED' && statusMap[r.event_name] === 'pending') statusMap[r.event_name] = 'passed';
            });
            Object.entries(statusMap).forEach(([name, status]) => {
                const el = defaultEventStatusEls[name];
                if (!el) return;
                // Write only real changes: rewriting an unchanged icon still
                // forces the browser to lay out the whole page again.
                const setIcon = (text, className, title) => {
                    if (el.textContent !== text) el.textContent = text;
                    if (el.className !== className) el.className = className;
                    if (el.title !== title) el.title = title;
                };
                if (status === 'passed') {
                    setIcon('✓', 'event-status-icon text-green-600 font-bold', 'PASSED');
                } else if (status === 'failed') {
                    setIcon('✕', 'event-status-icon text-red-600 font-bold', 'FAILED');
                } else {
                    setIcon('...', 'event-status-icon text-gray-400 font-bold', 'checking');
                }
            });
        }

        // One row of the Validator table.  Full renders and appended rows use
        // this same template, so both paths produce identical HTML.
        function validatorRowHtml(res) {
             return `
                    <tr class="hover:bg-gray-50 border-b text-sm">
                        <td class="py-2 px-3 text-purple-700 text-sm">${res.device_name}</td>
                        <td class="py-2 px-3 text-sm font-semibold ${res.status === 'PASSED' ? 'text-green-600' : 'text-red-600'}">${res.status}</td>
                        <td class="py-2 px-3"><span class="event-name-link cursor-pointer text-sm font-medium text-indigo-700 hover:underline" data-event-name="${escapeAttribute(res.event_name)}">${res.event_name}</span></td>
                        <td class="py-2 px-3 details-cell text-sm">${res.details}</td>
                        <td class="py-2 px-3 log-cell text-xs font-normal text-gray-600">${escapeHTML(res.raw_log || '')}</td>
                        <td class="py-2 px-3"><button class="view-json-btn text-xs bg-indigo-100 hover:bg-indigo-200 text-indigo-700 font-medium py-1 px-2 rounded" data-json='${escapeAttribute(res.json_data)}'>View JSON</button></td>
                    </tr>
                 `;
        }

        function validatorRowVisible(r) {
             const filterText = (document.getElementById('validatorEventFilterInput')?.value || '').toLowerCase().trim();
             const rawFilterText = (document.getElementById('validatorRawFilterInput')?.value || '').toLowerCase().trim();
             const sourceFilter = document.querySelector('input[name="validatorSourceFilter"]:checked')?.value || 'all';
                              if (selectedDevice !== 'all' && r.device_id !== selectedDevice) return false;
                 if (filterText && !(r.event_name || '').toLowerCase().includes(filterText)) return false;
                 if (rawFilterText && !(r.raw_log || '').toLowerCase().includes(rawFilterText)) return false;
                 if (sourceFilter !== 'all' && (r.source || 'firebase') !== sourceFilter) return false;
                 return true;
        }

        var validatorLive = createLiveTable({
             tbodyId: 'validatorTableBody',
             tabContentId: 'tabContentValidator',
             emptyHtml: '<tr><td colspan="6" class="text-center py-4">Waiting...</td></tr>',
             getRows: () => validator_results_cache,
             setRows: rows => { validator_results_cache = rows; },
             rowHtml: validatorRowHtml,
             visible: validatorRowVisible,
        });

        function renderValidatorTable(results) {
             validatorLive.renderFull(results);
        }

        renderDefaultAdEventMatrix();
        renderDefaultEventStatusList();
        refreshProfiles().catch(() => {});

        // Click default event to fill filter input
        document.getElementById('defaultEventStatusList')?.addEventListener('click', (e) => {
            const item = e.target.closest('.default-event-item');
            if (!item) return;
            const name = item.getAttribute('data-event-name') || '';
            const input = document.getElementById('validatorEventFilterInput');
            if (input) {
                input.value = name;
                input.focus();
                renderValidatorTable(validator_results_cache);
            }
        });


        // Click event name in results table to fill filter input
        document.getElementById('validatorTableBody')?.addEventListener('click', (e) => {
            const el = e.target.closest('.event-name-link');
            if (!el) return;
            const name = el.getAttribute('data-event-name') || '';
            const input = document.getElementById('validatorEventFilterInput');
            if (input) {
                input.value = name;
                input.focus();
                renderValidatorTable(validator_results_cache);
            }
        });

        document.getElementById('specificEventTableBody')?.addEventListener('click', (e) => {
            const el = e.target.closest('.event-name-link');
            if (!el) return;
            const name = el.getAttribute('data-event-name') || '';
            const input = document.getElementById('specificEventInput');
            if (input) {
                input.value = name;
                input.focus();
                socket.emit('update_specific_filter', {
                    eventNames: [name],
                    params: []
                });
                renderSpecificEventTable();
            }
        });

        async function switchSharedProfile(profileName) {
            if (!profileName) return;
            if (profileName === currentProfileName) {
                await refreshProfiles();
                return;
            }
            const res = await fetch('/api/profiles/select', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ profile_name: profileName })
            });
            const payload = await res.json();
            if (!payload.ok) {
                alert(payload.error || 'Failed to switch profile');
                await refreshProfiles();
                return;
            }
            validator_results_cache = [];
            renderValidatorTable(validator_results_cache);
            renderProfileOptions(payload);
        }

        document.getElementById('profileSelect')?.addEventListener('change', async (e) => {
            await switchSharedProfile(e.target.value);
        });

        document.getElementById('adRevenueProfileSelect')?.addEventListener('change', async (e) => {
            await switchSharedProfile(e.target.value);
        });

        document.getElementById('defaultAdEventProfileSelect')?.addEventListener('change', async (e) => {
            await switchSharedProfile(e.target.value);
        });

        document.getElementById('reloadProfileBtn')?.addEventListener('click', async () => {
            const res = await fetch('/api/profiles/reload', { method: 'POST' });
            const payload = await res.json();
            if (!payload.ok) {
                alert(payload.error || 'Failed to reload profile');
                return;
            }
            renderProfileOptions(payload);
        });

        document.getElementById('openProfileFolderBtn')?.addEventListener('click', async () => {
            const res = await fetch('/api/profiles/open-folder', { method: 'POST' });
            const payload = await res.json();
            if (!payload.ok) {
                alert(payload.error || 'Failed to open profile folder');
            }
        });

        document.getElementById('importProfileBtn')?.addEventListener('click', () => {
            document.getElementById('profileFileInput')?.click();
        });

        document.getElementById('profileFileInput')?.addEventListener('change', async (e) => {
            const file = e.target.files && e.target.files[0];
            if (!file) return;
            const formData = new FormData();
            formData.append('profile_file', file);
            const res = await fetch('/api/profiles/import', {
                method: 'POST',
                body: formData
            });
            const payload = await res.json();
            e.target.value = '';
            if (!payload.ok) {
                alert(payload.error || 'Failed to import profile');
                return;
            }
            validator_results_cache = [];
            renderValidatorTable(validator_results_cache);
            renderProfileOptions(payload);
        });

        document.getElementById('importBrightSdkBtn')?.addEventListener('click', () => {
            document.getElementById('brightSdkFileInput')?.click();
        });

        document.getElementById('clearBrightSdkBtn')?.addEventListener('click', () => {
            resetBrightSdkUiState();
        });

        document.getElementById('brightSkadPresetSelect')?.addEventListener('change', () => {
            updateBrightSkadPresetStatus();
            const presetName = document.getElementById('brightSkadPresetSelect')?.value || '';
            if (brightSkadLastPayload && presetName) {
                renderBrightSkadComparison(buildBrightSkadComparison(brightSkadLastPayload, presetName));
            }
        });

        document.getElementById('brightSdkFileInput')?.addEventListener('change', async (e) => {
            const file = e.target.files && e.target.files[0];
            if (!file) return;
            const formData = new FormData();
            formData.append('ipa_file', file);
            formData.append('preset_name', document.getElementById('brightSkadPresetSelect')?.value || 'C-192-iOS');
            const res = await fetch('/api/ipa/inspect', {
                method: 'POST',
                body: formData
            });
            const payload = await res.json();
            e.target.value = '';
            const appNameEl = document.getElementById('brightSdkAppNameValue');
            const valueEl = document.getElementById('brightSdkVersionValue');
            if (!payload.ok) {
                if (appNameEl) appNameEl.textContent = 'Not Found';
                if (valueEl) valueEl.textContent = 'Not Found';
                brightSkadLastPayload = null;
                renderBrightSkadComparison({rows: [], extra_identifiers: []});
                alert(payload.error || 'Failed to inspect IPA');
                return;
            }
            if (appNameEl) appNameEl.textContent = payload.app_name || 'Not Found';
            if (valueEl) valueEl.textContent = payload.brightsdk_version || 'Not Found';
            brightSkadLastPayload = payload;
            const presetName = document.getElementById('brightSkadPresetSelect')?.value || payload.bright_compare?.preset_name || '';
            renderBrightSkadComparison(buildBrightSkadComparison(payload, presetName));
        });

        // --- Socket Listeners (Renderers) ---
        socket.on('update_load_ads', (d) => { lastLoadAdsData = dedupeLogRecords(d); loadAdsLive.setAll(lastLoadAdsData); });
        socket.on('update_load_ads_ext', (d) => { lastLoadAdsExtData = dedupeLogRecords(d); loadAdsExtLive.setAll(lastLoadAdsExtData); });
        socket.on('load_ads_delta', (payload) => loadAdsLive.applyDelta(payload));
        socket.on('load_ads_ext_delta', (payload) => loadAdsExtLive.applyDelta(payload));
        socket.on('validator_delta', (payload) => {
            if (validatorLive.applyDelta(payload)) updateDefaultEventStatus(validator_results_cache);
        });
        socket.on('update_validator_table', (d) => {
            validator_results_cache = d || [];
            validatorLive.setAll(validator_results_cache);
            updateDefaultEventStatus(validator_results_cache);
        });

        socket.on('update_default_ad_events', (d) => {
            defaultAdEventData = d || {providers: [], formats: [], hits: [], simple_categories: [], simple_hits: []};
            renderDefaultAdEventMatrix();
        });

        socket.on('profile_updated', (payload) => {
            if (payload && typeof payload === 'object') renderProfileOptions(payload);
        });

        let lastSpecificEventData = [];

        // --- Shared live-table updater (Specific Validator, Validator) ---
        // New rows arrive as server deltas.  The table appends them with the
        // same row template a full render uses, so the HTML is identical to a
        // full rebuild.  A hidden tab only records that it must render later.
        // A large visible table is patched at most once per second: with
        // auto table layout every patch re-lays out the whole table.
        var LIVE_TABLE_LARGE_ROWS = 300;
        var LIVE_TABLE_LARGE_INTERVAL_MS = 1000;
        function createLiveTable(opts) {
            const state = {
                lastSeq: 0,
                renderedCount: 0,
                needsRender: false,
                pendingAppend: [],
                pendingRemove: 0,
                flushTimer: null,
                lastFlushAt: 0,
                leadWs: null,
            };
            const seqOf = r => Number(r && r.seq) || 0;
            function tabVisible() {
                const el = document.getElementById(opts.tabContentId);
                return !!el && !el.classList.contains('hidden');
            }
            // Leading whitespace of one rendered row (multi-line templates
            // start with a newline).  Kept so a patched table serialises
            // byte-for-byte like a fresh full render.
            function leadingWhitespace(row) {
                const html = opts.rowHtml(row);
                let i = 0;
                while (i < html.length && html.charCodeAt(i) <= 32) i++;
                return html.slice(0, i);
            }
            function removeLeadingRows(tbody, count) {
                let removed = 0;
                while (removed < count && tbody.firstChild) {
                    const node = tbody.firstChild;
                    if (node.nodeType === 1) removed++;
                    node.remove();
                }
                // The text between the removed row and the next one holds the
                // removed row's trailing whitespace plus the next row's
                // leading whitespace; a full render starts with the latter only.
                const first = tbody.firstChild;
                if (first && first.nodeType === 3) first.data = state.leadWs || '';
            }
            function clearPending() {
                state.pendingAppend = [];
                state.pendingRemove = 0;
                if (state.flushTimer) { clearTimeout(state.flushTimer); state.flushTimer = null; }
            }
            function renderFull(rows) {
                const tbody = document.getElementById(opts.tbodyId);
                if (!tbody) return;
                clearPending();
                state.needsRender = false;
                const visible = opts.makeFilter ? opts.makeFilter() : opts.visible;
                const filtered = dedupeLogRecords(rows || opts.getRows()).filter(visible);
                state.renderedCount = filtered.length;
                state.lastFlushAt = performance.now();
                if (filtered.length && state.leadWs === null) state.leadWs = leadingWhitespace(filtered[0]);
                if (filtered.length === 0) { tbody.innerHTML = typeof opts.emptyHtml === 'function' ? opts.emptyHtml() : opts.emptyHtml; }
                else {
                    tbody.innerHTML = filtered.map(opts.rowHtml).join('');
                }
            }
            function flush() {
                state.flushTimer = null;
                if (!tabVisible() || state.needsRender) { state.needsRender = true; clearPending(); return; }
                const tbody = document.getElementById(opts.tbodyId);
                if (!tbody) return;
                // An empty table shows the placeholder row; rebuild in that case.
                if (state.renderedCount === 0 || state.pendingRemove >= state.renderedCount) { renderFull(); return; }
                const appendRows = state.pendingAppend;
                const removeCount = state.pendingRemove;
                state.pendingAppend = [];
                state.pendingRemove = 0;
                if (appendRows.length && state.leadWs === null) state.leadWs = leadingWhitespace(appendRows[0]);
                if (removeCount) removeLeadingRows(tbody, removeCount);
                if (appendRows.length) tbody.insertAdjacentHTML('beforeend', appendRows.map(opts.rowHtml).join(''));
                state.renderedCount += appendRows.length - removeCount;
                state.lastFlushAt = performance.now();
            }
            function scheduleFlush() {
                if (state.flushTimer) return;
                if (state.renderedCount < LIVE_TABLE_LARGE_ROWS) { flush(); return; }
                const wait = Math.max(0, state.lastFlushAt + LIVE_TABLE_LARGE_INTERVAL_MS - performance.now());
                state.flushTimer = setTimeout(flush, wait);
            }
            return {
                state,
                tabVisible,
                renderFull,
                // Replace all rows (full snapshot from the server).
                setAll(rows) {
                    state.lastSeq = (rows || []).reduce((max, r) => Math.max(max, seqOf(r)), 0);
                    if (tabVisible()) renderFull();
                    else { clearPending(); state.needsRender = true; }
                },
                // Apply a delta: new rows plus `min_seq` (rows that left the server cache).
                applyDelta(payload) {
                    const minSeq = Number(payload?.min_seq) || 0;
                    const rows = opts.getRows();
                    const fresh = (payload?.rows || []).filter(r => seqOf(r) > state.lastSeq);
                    if (fresh.length) state.lastSeq = Math.max(state.lastSeq, ...fresh.map(seqOf));
                    const knownKeys = new Set(rows.map(logRecordKey));
                    const added = fresh.filter(r => !knownKeys.has(logRecordKey(r)));
                    const evicted = minSeq ? rows.filter(r => seqOf(r) < minSeq) : [];
                    let next = evicted.length ? rows.filter(r => seqOf(r) >= minSeq) : rows;
                    for (const r of added) next.push(r);
                    opts.setRows(next);
                    if (!added.length && !evicted.length) return false;
                    if (!tabVisible() || state.needsRender) { state.needsRender = true; clearPending(); return true; }
                    const visible = opts.makeFilter ? opts.makeFilter() : opts.visible;
                    for (const r of added) if (visible(r)) state.pendingAppend.push(r);
                    state.pendingRemove += evicted.filter(visible).length;
                    scheduleFlush();
                    return true;
                },
                onTabShown() {
                    if (state.needsRender) renderFull();
                },
            };
        }

        socket.on('update_specific_event_table', (d) => {
             lastSpecificEventData = dedupeLogRecords(d);
             specificLive.setAll(lastSpecificEventData);
        });

        // One row of the Specific Validator table.  Full renders and appended
        // rows use this same template, so both paths produce identical HTML.
        function specificRowHtml(res) {
             return `<tr class="hover:bg-gray-50 border-b text-sm"><td class="py-2 px-3 text-purple-700 text-sm">${res.device_name}</td><td class="py-2 px-3 text-sm font-semibold ${res.status === 'PASSED'?'text-green-600':'text-red-600'}">${res.status}</td><td class="py-2 px-3"><span class="event-name-link cursor-pointer text-sm font-medium text-indigo-700 hover:underline" data-event-name="${escapeAttribute(res.event_name)}">${res.event_name}</span></td><td class="py-2 px-3 details-cell text-sm">${res.details}</td><td class="py-2 px-3 log-cell text-xs font-normal text-gray-600">${escapeHTML(res.raw_log || '')}</td><td class="py-2 px-3"><button class="view-json-btn text-xs bg-indigo-100 hover:bg-indigo-200 text-indigo-700 font-medium py-1 px-2 rounded" data-json='${escapeAttribute(res.json_data)}'>View JSON</button></td></tr>`;
        }

        function specificRowVisible(r) {
             const sourceFilter = document.querySelector('input[name="specificSourceFilter"]:checked')?.value || 'all';
             const textFilter = (document.getElementById('specificParamInput')?.value || '').trim().toLowerCase();
             if (selectedDevice !== 'all' && r.device_id !== selectedDevice) return false;
             if (sourceFilter !== 'all' && (r.source || 'firebase') !== sourceFilter) return false;
             if (textFilter && !(r.raw_log || '').toLowerCase().includes(textFilter)) return false;
             return true;
        }

        var specificLive = createLiveTable({
             tbodyId: 'specificEventTableBody',
             tabContentId: 'tabContentSpecific',
             emptyHtml: '<tr><td colspan="6" class="text-center py-4">Waiting...</td></tr>',
             getRows: () => lastSpecificEventData,
             setRows: rows => { lastSpecificEventData = rows; },
             rowHtml: specificRowHtml,
             visible: specificRowVisible,
        });

        function renderSpecificEventTable() {
             specificLive.renderFull();
        }

        socket.on('specific_event_delta', (payload) => specificLive.applyDelta(payload));

        let lastAdRevenueData = [];

         socket.on('update_adrevenue_table', (d) => {
             lastAdRevenueData = dedupeLogRecords(d);
             adRevenueLive.setAll(lastAdRevenueData);
        });
        socket.on('adrevenue_delta', (payload) => adRevenueLive.applyDelta(payload));

        function adRevenueRowHtml(res) {
            return `<tr class="hover:bg-gray-50 border-b text-sm"><td class="py-2 px-3 text-purple-700 text-sm align-top whitespace-nowrap">${res.device_name}</td><td class="py-2 px-3 text-sm font-semibold ${res.status === 'PASSED'?'text-green-600':(res.status === 'FAILED'?'text-red-600':'text-orange-500')} align-top whitespace-nowrap">${res.status}</td><td class="py-2 px-3 align-top"><span class="event-name-link cursor-pointer text-sm font-medium text-indigo-700 hover:underline" data-event-name="${escapeAttribute(res.event_name)}">${res.event_name}</span></td><td class="py-2 px-3 details-cell text-sm align-top"><div class="adrevenue-panel adrevenue-details-panel">${res.details}</div></td><td class="py-2 px-3 log-cell text-xs font-normal text-gray-600 align-top"><div class="adrevenue-panel adrevenue-raw-panel">${escapeHTML(res.raw_log || '')}</div></td><td class="py-2 px-3 align-top whitespace-nowrap"><button class="view-json-btn text-xs bg-indigo-100 hover:bg-indigo-200 text-indigo-700 font-medium py-1 px-2 rounded" data-json='${escapeAttribute(res.json_data)}'>View JSON</button></td></tr>`;
        }

        var adRevenueLive = createLiveTable({
            tbodyId: 'adRevenueTableBody',
            tabContentId: 'tabContentAdRevenue',
            emptyHtml: '<tr><td colspan="6" class="text-center py-4">Waiting...</td></tr>',
            getRows: () => lastAdRevenueData,
            setRows: rows => { lastAdRevenueData = rows; },
            rowHtml: adRevenueRowHtml,
            makeFilter: () => {
            const filterText = document.getElementById('adRevenueFilterInput').value.toLowerCase();
            const sourceFilter = document.querySelector('input[name="adRevenueSourceFilter"]:checked')?.value || 'all';
                return r => {
                if (selectedDevice !== 'all' && r.device_id !== selectedDevice) return false;
                if (sourceFilter !== 'all' && (r.source || '').toLowerCase() !== sourceFilter) return false;
                if (filterText && !(r.raw_log || '').toLowerCase().includes(filterText)) return false;
                return true;
                };
            },
        });

        function renderAdRevenueTable() {
            adRevenueLive.renderFull();
        }

        // ============================================
        // === FIXED: Callback Table with Client Filter ===
        // ============================================
        
        let lastCallbackData = [];

        socket.on('callback_ad_delta', (payload) => callbackLive.applyDelta(payload));
        socket.on('update_callback_ad_table', (d) => {
            lastCallbackData = dedupeLogRecords(d);
            callbackLive.setAll(lastCallbackData);
        });

        function callbackRowHtml(res) {
                     const nameLower = (res.event_name || '').toLowerCase();
                     const isFailed = nameLower.includes('failed');
                     const isImpression = nameLower.includes('onimpression') || nameLower.includes('_onimpression');
                     const eventClass = isFailed ? 'text-red-600' : (isImpression ? 'text-blue-600' : '');
                     return `<tr class="hover:bg-gray-50 border-b text-sm"><td class="py-2 px-3 text-purple-700 text-sm align-top">${res.device_name}</td><td class="py-2 px-3 text-sm font-semibold align-top ${res.type==='Ad Event'?'text-orange-600':'text-cyan-600'}">${res.type}</td><td class="py-2 px-3 text-sm font-medium align-top ${eventClass}">${res.event_name}</td><td class="py-2 px-3 details-cell text-sm align-top"><div class="max-h-64 overflow-auto">${res.details}</div></td><td class="py-2 px-3 log-cell text-xs font-normal text-gray-600 align-top"><div class="max-h-64 overflow-auto whitespace-pre-wrap break-all">${escapeHTML(res.raw_log || '')}</div></td><td class="py-2 px-3 align-top"><button class="view-json-btn text-xs bg-indigo-100 hover:bg-indigo-200 text-indigo-700 font-medium py-1 px-2 rounded" data-json='${escapeAttribute(res.json_data)}'>View JSON</button></td></tr>`;
        }

        var callbackLive = createLiveTable({
            tbodyId: 'callbackAdTableBody',
            tabContentId: 'tabContentCallbackAd',
            emptyHtml: '<tr><td colspan="6" class="text-center py-4">Waiting...</td></tr>',
            getRows: () => lastCallbackData,
            setRows: rows => { lastCallbackData = rows; },
            rowHtml: callbackRowHtml,
            makeFilter: () => {
            // Get filter values. Multiple callback groups can be selected together.
            const selectedTypeFilters = Array.from(document.querySelectorAll('input[name="callbackType"]:checked'))
                .map(input => input.value)
                .filter(value => value !== 'all');
            const textFilter = document.getElementById('callbackAdFilterInput').value.toLowerCase();

                return r => {
                // Device filter
                if (selectedDevice !== 'all' && r.device_id !== selectedDevice) return false;
                
                // Type filter
                const callbackTypeMap = {
                    callback: 'Callback Levelplay',
                    gadsme_callback: 'Callback Gadsme',
                    adverty5_callback: 'Callback Adverty5',
                    max_callback: 'Callback Max',
                    ad_event: 'Ad Event',
                };
                if (selectedTypeFilters.length > 0 && !selectedTypeFilters.some(value => callbackTypeMap[value] === r.type)) return false;
                
                // Text filter
                if (textFilter && !r.raw_log.toLowerCase().includes(textFilter)) return false;

                return true;
                };
            },
        });

        function renderCallbackTable() {
            callbackLive.renderFull();
        }

        // Add listeners
        function bindCallbackCheckboxGroup() {
            document.querySelectorAll('input[name="callbackType"]').forEach(input => input.addEventListener('change', (event) => {
                const allInput = document.getElementById('callbackTypeAll');
                const specificInputs = Array.from(document.querySelectorAll('input[name="callbackType"]'))
                    .filter(item => item !== allInput);
                if (event.target === allInput) {
                    if (allInput.checked) specificInputs.forEach(item => item.checked = false);
                } else if (event.target.checked) {
                    allInput.checked = false;
                } else if (!specificInputs.some(item => item.checked)) {
                    allInput.checked = true;
                }
                renderCallbackTable();
            }));
        }
        bindCallbackCheckboxGroup();
        document.getElementById('callbackAdFilterInput').addEventListener('input', renderCallbackTable);

        let lastPriceRotationData = [];

        function resetPriceRotationUiState() {
            lastPriceRotationData = [];
            const filterInput = document.getElementById('priceRotationFilterInput');
            const allTypeFilter = document.getElementById('priceRotationTypeAll');
            const allAdTypeFilter = document.getElementById('priceRotationAdTypeAll');
            const tbody = document.getElementById('priceRotationTableBody');
            if (filterInput) filterInput.value = '';
            document.querySelectorAll('input[name="priceRotationTypeFilter"]').forEach(input => {
                input.checked = input === allTypeFilter;
            });
            document.querySelectorAll('input[name="priceRotationAdTypeFilter"]').forEach(input => {
                input.checked = input === allAdTypeFilter;
            });
            // Same placeholder as before, rendered through the live table so it
            // knows the table is empty again.
            if (tbody && typeof priceRotationLive !== 'undefined' && priceRotationLive) priceRotationLive.renderFull();
        }

        socket.on('price_rotation_delta', (payload) => priceRotationLive.applyDelta(payload));
        socket.on('update_price_rotation_table', (data) => {
            lastPriceRotationData = dedupeLogRecords(data);
            priceRotationLive.setAll(lastPriceRotationData);
        });

        function priceRotationRowHtml(res) {
                const jsonData = res.json_data && res.json_data !== '{}' ? res.json_data : '';
                const action = jsonData
                    ? `<button class="view-json-btn text-xs bg-indigo-100 hover:bg-indigo-200 text-indigo-700 font-medium py-1 px-2 rounded" data-json='${escapeAttribute(jsonData)}'>View JSON</button>`
                    : '<span class="text-xs text-gray-400">-</span>';
                return `<tr class="hover:bg-gray-50 border-b text-sm">
                    <td class="py-2 px-3 text-purple-700 text-sm align-top truncate" title="${escapeAttribute(res.device_name || res.device_id || '')}">${escapeHTML(res.device_name || res.device_id || '')}</td>
                    <td class="py-2 px-3 text-sm font-semibold text-cyan-600 align-top break-words">${escapeHTML(res.type || 'Unknown')}</td>
                    <td class="py-2 px-3 align-top price-rotation-details"><pre class="text-xs font-mono whitespace-pre-wrap break-all max-h-64 overflow-auto">${escapeHTML(res.details || '')}</pre></td>
                    <td class="py-2 px-3 log-cell text-xs font-normal text-gray-600 align-top"><div class="max-h-64 overflow-auto whitespace-pre-wrap break-all">${escapeHTML(res.raw_log || '')}</div></td>
                    <td class="py-2 px-3 align-top whitespace-nowrap">${action}</td>
                </tr>`;
        }

        var priceRotationLive = createLiveTable({
            tbodyId: 'priceRotationTableBody',
            tabContentId: 'tabContentPriceRotation',
            emptyHtml: '<tr><td colspan="5" class="text-center py-4">Waiting...</td></tr>',
            getRows: () => lastPriceRotationData,
            setRows: rows => { lastPriceRotationData = rows; },
            rowHtml: priceRotationRowHtml,
            makeFilter: () => {
            const filterInput = document.getElementById('priceRotationFilterInput');
            const selectedTypeFilters = Array.from(document.querySelectorAll('input[name="priceRotationTypeFilter"]:checked'))
                .map(input => input.value)
                .filter(value => value !== 'all');
            const selectedAdTypeFilters = Array.from(document.querySelectorAll('input[name="priceRotationAdTypeFilter"]:checked'))
                .map(input => input.value)
                .filter(value => value !== 'all');
            const textFilter = (filterInput?.value || '').toLowerCase();
            const priceRotationTypeAliases = {
                max: new Set(['max', 'applovin', 'applovinmax'])
            };
            const normalizePriceRotationType = value => String(value || '')
                .trim()
                .toLowerCase()
                .replace(/[^a-z0-9]+/g, '');
                return res => {
                if (selectedDevice !== 'all' && res.device_id !== selectedDevice) return false;
                const rotationType = normalizePriceRotationType(res.type);
                if (rotationType === 'ascendx' || rotationType === 'cloudx') return false;
                if (selectedTypeFilters.length > 0 && !selectedTypeFilters.some(value => {
                    const aliases = priceRotationTypeAliases[value] || new Set([value]);
                    return aliases.has(rotationType);
                })) return false;
                const rawLog = (res.raw_log || '').toLowerCase();
                // Ad type comes from the row's own [Ad,<Type> marker, not from words in the payload
                // (a Banner log lists "mrec"/"rewarded" placement ids too).
                const adType = String(res.bidding_name || '').toLowerCase();
                if (selectedAdTypeFilters.length > 0 && !selectedAdTypeFilters.includes(adType)) return false;
                if (textFilter && !rawLog.includes(textFilter)) return false;
                return true;
                };
            },
        });

        function renderPriceRotationTable() {
            priceRotationLive.renderFull();
        }

        document.getElementById('priceRotationFilterInput')?.addEventListener('input', renderPriceRotationTable);
        function bindPriceRotationCheckboxGroup(inputName, allInputId) {
            document.querySelectorAll(`input[name="${inputName}"]`).forEach(input => input.addEventListener('change', (event) => {
                const allInput = document.getElementById(allInputId);
                const specificInputs = Array.from(document.querySelectorAll(`input[name="${inputName}"]`))
                    .filter(item => item !== allInput);
                if (event.target === allInput) {
                    if (allInput.checked) specificInputs.forEach(item => item.checked = false);
                } else if (event.target.checked) {
                    allInput.checked = false;
                } else if (!specificInputs.some(item => item.checked)) {
                    allInput.checked = true;
                }
                renderPriceRotationTable();
            }));
        }

        bindPriceRotationCheckboxGroup('priceRotationTypeFilter', 'priceRotationTypeAll');
        bindPriceRotationCheckboxGroup('priceRotationAdTypeFilter', 'priceRotationAdTypeAll');

        socket.on('update_sdk_check_table', (data) => {
            const tbody = document.getElementById(activePlatform === 'ios' ? 'sdkCheckIosTableBody' : 'sdkCheckTableBody');
            if (!tbody) return;
            tbody.innerHTML = data.map(res => {
                 let rowClass = (selectedDevice !== 'all' && res.status !== 'HEADER') ? 'pl-8' : '';
                 let statusText = '';
                 if (res.status === 'PASSED') statusText = '<span class="font-semibold text-green-600"> - PASSED</span>';
                 else if (res.status === 'FAILED') statusText = '<span class="font-semibold text-red-600"> - FAILED</span>';
                 else if (res.status === 'NOT_FOUND') statusText = '<span class="font-semibold text-red-600"> - Not Found</span>';
                 else if (res.status === 'FOUND') statusText = '<span class="font-semibold text-amber-600"> - FOUND</span>';
                 else if (res.status === 'HEADER') rowClass += ' font-semibold text-indigo-600 bg-gray-50';
                 else if (res.status === 'LABEL') rowClass += ' font-bold text-indigo-700 pt-3';
                 else if (res.status === 'SECTION') rowClass += ' font-bold text-slate-500 pt-4 border-t border-gray-200';
                 else if (res.status === 'WAITING') rowClass += ' text-gray-500 italic';
                 // Same text size as the other result tables (and it follows the zoom):
                 // an unsized <pre> fell back to the browser's larger monospace size.
                 const sizeClass = res.status === 'LABEL' ? 'text-sm' : 'text-xs';
                 
                 // Filter
                 if (selectedDevice !== 'all' && res.device_id !== selectedDevice && res.status !== 'LABEL' && res.status !== 'SECTION' && res.status !== 'WAITING') return '';
                 
                 return `<tr><td class="py-1 px-4 ${rowClass}"><pre class="font-mono ${sizeClass} leading-5" style="margin: 0; white-space: pre-wrap;">${escapeHTML(res.display_text)}${statusText}</pre></td></tr>`;
            }).join('');
        });

        socket.on('runtime_reset', () => {
            resetRuntimeUiForPlatformSwitch();
        });

        let lastPackageLogs = [];
        let selectedPackageRowKeys = new Set();
        let lastPackageFilterSignature = '';
        let lastPackageRenderedCount = 0;
        let lastPackageFirstRowKey = '';
        let lastPackageLastRowKey = '';
        let packageHistorySessions = [];
        let packageUiPaused = false;
        let pausedPackageSnapshot = [];

        function getPackageRowKey(l) {
            // Live rows are unique by seq; history rows keep the record key.
            if (l && l.seq) return 'seq:' + l.seq;
            return logRecordKey(l);
        }

        function getPackageFilterState() {
            const selectedQuickFilter = document.querySelector('input[name="tagQuickFilter"]:checked');
            return {
                selectedDevice,
                filterText: document.getElementById('packageFilterInput').value.toLowerCase(),
                filterText2: document.getElementById('packageFilterInput2').value.toLowerCase(),
                filterText3: document.getElementById('packageFilterInput3').value.toLowerCase(),
                tagFilter: document.getElementById('packageTagFilterInput').value.toLowerCase(),
                quick: resolveQuickFilter(selectedQuickFilter?.value || ''),
                errorsOnly: document.getElementById('showErrorsOnly').checked,
                warningsOnly: document.getElementById('showWarningsOnly').checked,
            };
        }

        function filterPackageLogs(logs, state) {
            return logs.filter(l => {
                if (state.selectedDevice !== 'all' && l.device_id !== state.selectedDevice) return false;
                const isWarningLevel = l.level === 'W';
                if (state.errorsOnly && state.warningsOnly) {
                    if (!(l.is_error || isWarningLevel)) return false;
                } else if (state.errorsOnly) {
                    if (!l.is_error) return false;
                } else if (state.warningsOnly) {
                    if (!isWarningLevel) return false;
                }
                // Message filters search the whole log line (time, level, tag,
                // message, device), like the saved-session search does.
                const logText = `${l.time_display || l.time || ''} ${l.level || ''} ${l.tag || ''}: ${l.message || ''} ${l.log || ''} ${l.device_name || ''}`;
                const logHaystack = logText.toLowerCase();
                const tagHaystack = `${l.tag || ''}`.toLowerCase();
                if (state.quick) {
                    const quick = state.quick;
                    if (quick.tag && !tagHaystack.includes(quick.tag)) return false;
                    if (quick.terms.some(term => !logHaystack.includes(term))) return false;
                }
                if (state.tagFilter && !tagHaystack.includes(state.tagFilter)) return false;
                if (state.filterText && !logHaystack.includes(state.filterText)) return false;
                if (state.filterText2 && !logHaystack.includes(state.filterText2)) return false;
                if (state.filterText3 && !logHaystack.includes(state.filterText3)) return false;
                return true;
            });
        }

        function packageRowHtml(l, idx) {
            const msgText = (l.message || l.log || '');
            const isErrorLevel = (l.level === 'E' || l.level === 'F');
            const isWarningLevel = l.level === 'W';
            const rowClass = isErrorLevel ? 'text-red-500' : (isWarningLevel ? 'text-amber-500' : '');
            const msgClass = isErrorLevel ? 'text-red-500' : (isWarningLevel ? 'text-amber-500' : '');
            const rowKey = getPackageRowKey(l);
            const selectedClass = selectedPackageRowKeys.has(rowKey) ? 'selected' : '';
            return `<tr class="package-log-row hover:bg-gray-50 ${rowClass} ${selectedClass}" data-row-key="${encodeURIComponent(rowKey)}" data-row-index="${idx}"><td class="py-1.5 px-2 font-mono text-[11px] leading-4 time-cell col-time">${escapeHTML(l.time_display || l.time || '')}</td><td class="py-1.5 pr-1 pl-2 font-mono text-[11px] leading-4 tag-cell col-tag" title="${escapeHTML(l.tag || '')}">${escapeHTML(l.tag || '')}</td><td class="py-1.5 pl-1 pr-3 font-mono text-[11px] leading-4 log-cell message-cell col-message ${msgClass}">${escapeHTML(msgText)}</td></tr>`;
        }

        // --- Live Package Log view (virtualized) ---
        // lastPackageLogs is the client store, oldest first, holding up to
        // PACKAGE_STORE_MAX_ROWS rows.  packageView holds the rows that pass
        // the current filters.  Only the rows inside the viewport (plus a
        // small overscan) exist in the DOM; spacer rows keep the scrollbar
        // the size of the whole view.
        const PACKAGE_STORE_MAX_ROWS = 200000;
        const PACKAGE_STORE_TRIM_SLACK = 20000;
        const PACKAGE_VIEW_OVERSCAN = 40;
        let packageView = [];
        let packageViewSignature = '';
        let packageRowHeight = 18;
        let packageStickToBottom = true;
        let packageNewRowsWhileAway = 0;
        let packagePausedAtSeq = 0;
        let packagePausedNewRows = 0;
        let packageViewportFirst = -1;
        let packageViewportLast = -1;
        let packageViewportDirty = true;
        let packageViewportFramePending = false;
        // Rows older than the live store, loaded from SQLite while the user
        // scrolls up.  While they are shown the store is not trimmed, so the
        // view never gets a hole between history and live rows.
        const PACKAGE_STORE_HARD_MAX_ROWS = 400000;
        const PACKAGE_OLDER_PAGE_ROWS = 2000;
        let packageHistoryPrefix = [];
        let packageOlderLoading = false;
        let packageOlderExhausted = false;
        let packageSessionId = null;
        // "Clear log" hides rows up to this seq on screen only.  The server
        // store and the recorded SQLite session are not touched.
        let packageClearedAtSeq = 0;

        function rebuildPackageView(state, signature) {
            const live = lastPackageLogs.filter(row => row.seq > packageClearedAtSeq
                && (!packageUiPaused || row.seq <= packagePausedAtSeq));
            const source = packageHistoryPrefix.length ? packageHistoryPrefix.concat(live) : live;
            packageView = filterPackageLogs(source, state);
            packageViewSignature = signature;
            packageViewportDirty = true;
        }

        function appendToPackageStore(rows) {
            for (const row of rows) lastPackageLogs.push(row);
            let keptFromSeq = 0;
            let prefixDropped = false;
            if (packageHistoryPrefix.length && lastPackageLogs.length > PACKAGE_STORE_HARD_MAX_ROWS) {
                // Memory guard while browsing history for a long time.
                packageHistoryPrefix = [];
                packageOlderExhausted = false;
                prefixDropped = true;
            }
            if (!packageHistoryPrefix.length && lastPackageLogs.length > PACKAGE_STORE_MAX_ROWS + PACKAGE_STORE_TRIM_SLACK) {
                lastPackageLogs.splice(0, lastPackageLogs.length - PACKAGE_STORE_MAX_ROWS);
                keptFromSeq = lastPackageLogs[0].seq;
            }
            if (packageUiPaused) {
                packagePausedNewRows += rows.length;
                updatePackagePauseLabel();
                return;
            }
            const state = getPackageFilterState();
            const signature = JSON.stringify(state);
            if (prefixDropped || signature !== packageViewSignature) {
                rebuildPackageView(state, signature);
                return;
            }
            const matched = filterPackageLogs(rows, state);
            for (const row of matched) packageView.push(row);
            if (keptFromSeq) {
                let dropped = 0;
                while (dropped < packageView.length && packageView[dropped].seq < keptFromSeq) dropped++;
                if (dropped) {
                    packageView.splice(0, dropped);
                    if (!packageStickToBottom) {
                        // Keep the rows the user is reading in place.
                        const container = document.getElementById('packageLogContainer');
                        if (container) container.scrollTop = Math.max(0, container.scrollTop - dropped * packageRowHeight);
                    }
                }
            }
            if (matched.length) {
                packageViewportDirty = true;
                if (!packageStickToBottom) {
                    packageNewRowsWhileAway += matched.length;
                    updatePackageNewRowsButton();
                }
            }
        }

        function packageAutoScrollEnabled() {
            const autoScroll = document.getElementById('autoScroll');
            return !autoScroll || autoScroll.checked;
        }

        function updatePackageNewRowsButton() {
            const btn = document.getElementById('packageNewRowsBtn');
            if (!btn) return;
            const show = !packageStickToBottom && packageNewRowsWhileAway > 0;
            btn.classList.toggle('hidden', !show);
            if (show) btn.textContent = `${packageNewRowsWhileAway.toLocaleString()} dòng mới ↓`;
        }

        function renderPackageViewport(force = false) {
            const tbody = document.getElementById('packageLogTableBody');
            const container = document.getElementById('packageLogContainer');
            if (!tbody || !container) return;
            const head = container.querySelector('thead');
            const headHeight = head ? head.offsetHeight : 0;
            const viewHeight = container.clientHeight || 600;
            const rowHeight = packageRowHeight;
            const total = packageView.length;
            const pinned = packageStickToBottom && packageAutoScrollEnabled() && !packageUiPaused;
            const scrollTop = pinned
                ? Math.max(0, headHeight + total * rowHeight - viewHeight)
                : container.scrollTop;
            const bodyTop = Math.max(0, scrollTop - headHeight);
            const first = Math.max(0, Math.min(total, Math.floor(bodyTop / rowHeight) - PACKAGE_VIEW_OVERSCAN));
            const last = Math.min(total, Math.ceil((bodyTop + viewHeight) / rowHeight) + PACKAGE_VIEW_OVERSCAN);
            if (!force && !packageViewportDirty && first === packageViewportFirst && last === packageViewportLast) return;
            const html = [];
            if (first > 0) html.push(`<tr class="package-log-spacer"><td colspan="3" style="height:${first * rowHeight}px"></td></tr>`);
            for (let i = first; i < last; i++) html.push(packageRowHtml(packageView[i], i));
            const bottom = (total - last) * rowHeight;
            if (bottom > 0) html.push(`<tr class="package-log-spacer"><td colspan="3" style="height:${bottom}px"></td></tr>`);
            tbody.innerHTML = html.join('');
            packageViewportFirst = first;
            packageViewportLast = last;
            packageViewportDirty = false;
            if (pinned) container.scrollTop = container.scrollHeight;
            const sample = tbody.querySelector('tr.package-log-row');
            const measured = sample ? sample.getBoundingClientRect().height : 0;
            if (measured > 0 && Math.abs(measured - packageRowHeight) > 0.5) {
                // Spacer math must use the real row height or the scrollbar drifts.
                packageRowHeight = measured;
                packageViewportDirty = true;
                schedulePackageViewportRender();
            }
        }

        function schedulePackageViewportRender() {
            if (packageViewportFramePending) return;
            packageViewportFramePending = true;
            setTimeout(() => {
                packageViewportFramePending = false;
                renderPackageViewport();
            }, 16);
        }

        // Status badge for loading older rows.  Informational messages hide
        // themselves so the badge never sits over the first log row.
        var packageOlderStatusTimer = null;
        function setPackageOlderStatus(text, autoHideMs = 0) {
            const el = document.getElementById('packageOlderStatus');
            if (!el) return;
            clearTimeout(packageOlderStatusTimer);
            el.textContent = text || '';
            el.classList.toggle('hidden', !text);
            if (text && autoHideMs > 0) packageOlderStatusTimer = setTimeout(() => setPackageOlderStatus(''), autoHideMs);
        }

        function releasePackageHistoryPrefix() {
            // Back at the newest rows: drop history rows so the store can be
            // trimmed again.
            if (!packageHistoryPrefix.length) return;
            packageHistoryPrefix = [];
            packageOlderExhausted = false;
            packageSelectionAnchor = null;
            setPackageOlderStatus('');
            renderPackageLogTable(true);
        }

        function loadOlderPackageRows() {
            if (packageOlderLoading || packageOlderExhausted) return;
            const oldest = packageHistoryPrefix[0] || lastPackageLogs[0];
            // Never scroll back past a "Clear log" point.
            if (!oldest || !oldest.seq || oldest.seq <= packageClearedAtSeq + 1) return;
            const requestStream = packageStreamId;
            const beforeSeq = oldest.seq;
            const params = new URLSearchParams({ before_seq: String(beforeSeq), limit: String(PACKAGE_OLDER_PAGE_ROWS) });
            if (packageSessionId) params.set('session_id', String(packageSessionId));
            packageOlderLoading = true;
            setPackageOlderStatus('Đang tải dòng cũ từ lịch sử…');
            fetch(`/api/package-log/older?${params.toString()}`)
                .then(r => r.json())
                .then(data => {
                    if (requestStream !== packageStreamId) return;
                    if (!data.ok) throw new Error(data.error || 'failed_to_load_older_rows');
                    const rows = (data.rows || []).filter(row => row.seq < beforeSeq && row.seq > packageClearedAtSeq);
                    if (!data.has_more) packageOlderExhausted = true;
                    if (!rows.length) {
                        // Nothing older: only say so when older rows were
                        // already loaded; otherwise the first row is in view.
                        setPackageOlderStatus(packageOlderExhausted && packageHistoryPrefix.length ? 'Đã tới đầu session' : '', 2500);
                        return;
                    }
                    packageHistoryPrefix = rows.concat(packageHistoryPrefix);
                    const state = getPackageFilterState();
                    const signature = JSON.stringify(state);
                    const matched = filterPackageLogs(rows, state);
                    if (signature === packageViewSignature) {
                        packageView = matched.concat(packageView);
                        if (packageSelectionAnchor !== null) packageSelectionAnchor += matched.length;
                        const container = document.getElementById('packageLogContainer');
                        // Keep the row under the cursor in place.
                        if (container) container.scrollTop += matched.length * packageRowHeight;
                        packageViewportDirty = true;
                        renderPackageViewport(true);
                    } else {
                        renderPackageLogTable(true);
                    }
                    setPackageOlderStatus(`+${packageHistoryPrefix.length.toLocaleString()} dòng cũ từ lịch sử` + (packageOlderExhausted ? ' (đầu session)' : ''), 3000);
                })
                .catch(err => setPackageOlderStatus(`Không tải được dòng cũ: ${err}`, 6000))
                .finally(() => { packageOlderLoading = false; });
        }

        function renderPackageLogTable(forceFull = false) {
            const state = getPackageFilterState();
            const signature = JSON.stringify(state);
            const filterChanged = signature !== packageViewSignature;
            if (forceFull || filterChanged) rebuildPackageView(state, signature);
            if (filterChanged && selectedPackageRowKeys.size && revealSelectedPackageRow()) return;
            renderPackageViewport(forceFull);
        }

        // After a filter change (Clear filter, All, typing), keep the selected
        // row and scroll the new view so it sits in the middle.
        function revealSelectedPackageRow() {
            const container = document.getElementById('packageLogContainer');
            if (!container) return false;
            const idx = packageView.findIndex(row => selectedPackageRowKeys.has(getPackageRowKey(row)));
            if (idx < 0) return false;
            packageSelectionAnchor = idx;
            packageStickToBottom = false;
            renderPackageViewport(true);
            const head = container.querySelector('thead');
            const headHeight = head ? head.offsetHeight : 0;
            container.scrollTop = Math.max(0, headHeight + idx * packageRowHeight - (container.clientHeight - headHeight) / 2);
            packageLastScrollTop = container.scrollTop;
            packageViewportDirty = true;
            renderPackageViewport(true);
            updatePackageNewRowsButton();
            return true;
        }

        var packageLastScrollTop = 0;
        document.getElementById('packageLogContainer')?.addEventListener('scroll', () => {
            const container = document.getElementById('packageLogContainer');
            const scrolledUp = container.scrollTop < packageLastScrollTop;
            packageLastScrollTop = container.scrollTop;
            const atBottom = container.scrollTop + container.clientHeight >= container.scrollHeight - packageRowHeight * 2;
            packageStickToBottom = atBottom;
            if (atBottom) packageNewRowsWhileAway = 0;
            updatePackageNewRowsButton();
            if (atBottom && packageAutoScrollEnabled()) releasePackageHistoryPrefix();
            // Fetch older history only while the user scrolls up near the top.
            if (scrolledUp && container.scrollTop < packageRowHeight * 30) loadOlderPackageRows();
            schedulePackageViewportRender();
        }, { passive: true });

        document.getElementById('packageNewRowsBtn')?.addEventListener('click', () => {
            packageStickToBottom = true;
            packageNewRowsWhileAway = 0;
            updatePackageNewRowsButton();
            if (packageHistoryPrefix.length) releasePackageHistoryPrefix();
            renderPackageViewport(true);
        });

        document.getElementById('autoScroll')?.addEventListener('change', (e) => {
            if (e.target.checked) {
                packageStickToBottom = true;
                packageNewRowsWhileAway = 0;
                updatePackageNewRowsButton();
                releasePackageHistoryPrefix();
            }
            renderPackageViewport(true);
        });

        window.addEventListener('resize', () => schedulePackageViewportRender());

        socket.on('package_log_db_status', (status) => {
            const banner = document.getElementById('packageDbWarning');
            if (!banner) return;
            const dropped = Number(status?.dropped_rows || 0);
            const error = String(status?.error || '');
            const parts = [];
            if (error) parts.push(`Không ghi được lịch sử Package Log (đang thử lại): ${error}`);
            if (dropped > 0) parts.push(`${dropped.toLocaleString()} dòng không lưu được vào lịch sử (vẫn còn trên màn hình nếu chưa bị cắt).`);
            banner.textContent = parts.join(' ');
            banner.classList.toggle('hidden', parts.length === 0);
        });

        function searchWholePackageSession() {
            // Live filters cover the in-memory rows; this runs the same
            // Filter 1-3 / Tag / quick filters on every saved row of the
            // session through the History view.
            const message1 = document.getElementById('packageFilterInput')?.value || '';
            const message2 = document.getElementById('packageFilterInput2')?.value || '';
            const message3 = document.getElementById('packageFilterInput3')?.value || '';
            const tag = document.getElementById('packageTagFilterInput')?.value || '';
            const quickId = document.querySelector('input[name="tagQuickFilter"]:checked')?.value || '';
            const modal = document.getElementById('packageHistoryModal');
            if (!modal) return;
            modal.style.zIndex = '60';
            modal.classList.remove('hidden');
            setPackageHistoryPlatform(activePlatform, false);
            fetch(`/api/package-log/sessions?limit=500&platform=${packageHistoryPlatform}`)
                .then(r => r.json())
                .then(data => {
                    if (!data.ok) throw new Error(data.error || 'failed_to_load_sessions');
                    renderPackageHistorySessions(data);
                    loadPackageHistoryMaintenance();
                    const select = document.getElementById('packageHistorySessionSelect');
                    if (select && packageSessionId && Array.from(select.options).some(o => o.value === String(packageSessionId))) {
                        select.value = String(packageSessionId);
                    }
                    document.getElementById('packageHistoryFilterInput').value = message1;
                    document.getElementById('packageHistoryFilterInput2').value = message2;
                    document.getElementById('packageHistoryFilterInput4').value = message3;
                    document.getElementById('packageHistoryFilterInput3').value = tag;
                    renderHistoryQuickFilterOptions();
                    document.getElementById('packageHistoryQuickFilter').value = quickId;
                    loadSelectedPackageHistory(false);
                })
                .catch(err => {
                    document.getElementById('packageHistoryMeta').textContent = `Failed to load sessions: ${err}`;
                });
        }
        document.getElementById('searchPackageSessionBtn')?.addEventListener('click', searchWholePackageSession);

        // --- Package Log history maintenance (size, retention, compact) ---
        let packageHistoryMaintenance = null;
        function formatPackageBytes(bytes) {
            const value = Number(bytes || 0);
            if (value >= 1024 * 1024 * 1024) return `${(value / 1024 / 1024 / 1024).toFixed(2)} GB`;
            return `${Math.round(value / 1024 / 1024)} MB`;
        }
        function renderPackageHistoryMaintenance(info) {
            packageHistoryMaintenance = info;
            const infoEl = document.getElementById('packageHistoryStorageInfo');
            const retentionBtn = document.getElementById('applyPackageRetentionBtn');
            const compactBtn = document.getElementById('compactPackageHistoryBtn');
            if (!infoEl || !info || !info.ok) return;
            const policy = info.policy || {};
            const cleanup = info.cleanup || {};
            const policyText = `giữ ${policy.days} ngày / ${formatPackageBytes(policy.max_bytes)}`;
            const autoText = policy.confirmed ? 'tự dọn mỗi giờ' : 'chưa bật tự dọn';
            const cleanupText = cleanup.sessions > 0
                ? `Có thể dọn ${cleanup.sessions} session (${Number(cleanup.rows).toLocaleString()} dòng, khoảng ${formatPackageBytes(cleanup.estimated_bytes)}) từ ${cleanup.oldest_label}.`
                : 'Không có session nào cần dọn.';
            infoEl.textContent = `Lịch sử: ${formatPackageBytes(info.usage.file_bytes)} · ${info.total_sessions} session · ${Number(info.total_rows).toLocaleString()} dòng · Chính sách: ${policyText} (${autoText}). ${cleanupText}`;
            if (retentionBtn) {
                retentionBtn.classList.toggle('hidden', cleanup.sessions === 0 && policy.confirmed);
                retentionBtn.textContent = cleanup.sessions > 0 ? `Dọn ${cleanup.sessions} session cũ` : 'Bật tự dọn';
            }
            if (compactBtn) {
                compactBtn.disabled = !!info.capturing;
                compactBtn.title = info.capturing
                    ? 'Dừng Package Log trước khi Compact'
                    : 'Thu nhỏ file lịch sử và tạo index cho cuộn xem log cũ';
            }
        }
        function loadPackageHistoryMaintenance() {
            fetch('/api/package-log/maintenance')
                .then(r => r.json())
                .then(renderPackageHistoryMaintenance)
                .catch(err => {
                    const infoEl = document.getElementById('packageHistoryStorageInfo');
                    if (infoEl) infoEl.textContent = `Không đọc được dung lượng lịch sử: ${err}`;
                });
        }
        document.getElementById('applyPackageRetentionBtn')?.addEventListener('click', () => {
            const info = packageHistoryMaintenance || {};
            const cleanup = info.cleanup || {};
            const policy = info.policy || {};
            const lines = [
                cleanup.sessions > 0
                    ? `Xóa vĩnh viễn ${cleanup.sessions} session (${Number(cleanup.rows).toLocaleString()} dòng, khoảng ${formatPackageBytes(cleanup.estimated_bytes)})?`
                    : 'Bật tự dọn lịch sử Package Log?',
                `Chính sách: giữ ${policy.days} ngày, tối đa ${formatPackageBytes(policy.max_bytes)}. Session đang ghi không bao giờ bị xóa.`,
                'Sau khi đồng ý, app tự dọn theo chính sách mỗi giờ. Dữ liệu đã xóa không khôi phục được.',
            ];
            if (!confirm(lines.join(String.fromCharCode(10)))) return;
            const infoEl = document.getElementById('packageHistoryStorageInfo');
            if (infoEl) infoEl.textContent = 'Đang dọn lịch sử…';
            fetch('/api/package-log/retention/apply', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ confirm: true }),
            })
                .then(r => r.json())
                .then(result => {
                    if (!result.ok) throw new Error(result.error || 'retention_failed');
                    loadPackageHistorySessions();
                })
                .catch(err => { if (infoEl) infoEl.textContent = `Dọn lịch sử thất bại: ${err}`; });
        });
        document.getElementById('compactPackageHistoryBtn')?.addEventListener('click', () => {
            const message = [
                'Compact file lịch sử Package Log?',
                'Với file lớn có thể mất vài chục giây; app không ghi lịch sử trong lúc đó.',
            ].join(String.fromCharCode(10));
            if (!confirm(message)) return;
            const infoEl = document.getElementById('packageHistoryStorageInfo');
            if (infoEl) infoEl.textContent = 'Đang compact lịch sử…';
            fetch('/api/package-log/compact', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ confirm: true }),
            })
                .then(r => r.json())
                .then(result => {
                    if (!result.ok) {
                        throw new Error(result.error === 'capture_running' ? 'đang chạy Package Log, hãy Stop trước' : (result.error || 'compact_failed'));
                    }
                    if (infoEl) infoEl.textContent = `Compact xong: ${formatPackageBytes(result.before.file_bytes)} → ${formatPackageBytes(result.after.file_bytes)} (${result.seconds}s).`;
                    setTimeout(loadPackageHistoryMaintenance, 1500);
                })
                .catch(err => { if (infoEl) infoEl.textContent = `Compact thất bại: ${err}`; });
        });



        // Live Package Log rows arrive as ordered deltas.  Each row has a
        // server-assigned `seq`; `packageStreamId` changes on Start/Stop/Clear.
        let packageStreamId = null;
        let lastPackageSeq = 0;
        let packageSyncPending = false;
        let packageLiveRenderPending = false;
        function requestPackageLogSync() {
            packageSyncPending = true;
            socket.emit('package_log_sync', {
                stream: packageStreamId,
                since_seq: lastPackageSeq,
                // The server replay window; the client store keeps up to
                // PACKAGE_STORE_MAX_ROWS rows as live deltas arrive.
                limit: 50000,
            });
        }
        function resetPackageLogStore(streamId, sessionId) {
            packageStreamId = (streamId === undefined) ? null : streamId;
            if (sessionId !== undefined) packageSessionId = sessionId || null;
            packageHistoryPrefix = [];
            packageOlderExhausted = false;
            packageOlderLoading = false;
            setPackageOlderStatus('');
            lastPackageSeq = 0;
            packageClearedAtSeq = 0;
            lastPackageLogs = [];
            packageView = [];
            packageViewSignature = '';
            packageViewportDirty = true;
            packageStickToBottom = true;
            packageNewRowsWhileAway = 0;
            packagePausedNewRows = 0;
            selectedPackageRowKeys.clear();
            updatePackageNewRowsButton();
            updatePackagePauseLabel();
        }
        function scheduleLivePackageRender() {
            // Coalesce bursts of deltas into one render.  A timer (not
            // requestAnimationFrame) keeps rendering while the window is
            // hidden or minimized, as the previous snapshot renderer did.
            if (packageLiveRenderPending) return;
            packageLiveRenderPending = true;
            setTimeout(() => {
                packageLiveRenderPending = false;
                if (!packageUiPaused) renderPackageLogTable();
            }, 50);
        }
        socket.on('connect', () => requestPackageLogSync());
        socket.on('package_log_reset', (payload) => {
            resetPackageLogStore(payload ? payload.stream : null, payload ? payload.session_id : null);
            if (payload && 'package_id' in payload) {
                packageStreamTarget = payload.package_id || '';
                renderPackageStreamProjects();
            }
            renderPackageLogTable(true);
        });
        socket.on('package_log_delta', (payload) => {
            if (!payload || !Array.isArray(payload.rows)) return;
            if (payload.sync) {
                packageSyncPending = false;
            } else if (packageSyncPending) {
                // The socket is ordered: the pending sync reply already covers
                // every row emitted before it.
                return;
            }
            if (packageStreamId === null) packageStreamId = payload.stream;
            if (payload.stream !== packageStreamId) {
                requestPackageLogSync();
                return;
            }
            const fresh = payload.rows.filter(row => row.seq > lastPackageSeq);
            if (!fresh.length) return;
            if (!payload.sync && lastPackageSeq > 0 && fresh[0].seq > lastPackageSeq + 1) {
                // A delta was missed (for example during a reconnect).
                requestPackageLogSync();
                return;
            }
            lastPackageSeq = fresh[fresh.length - 1].seq;
            appendToPackageStore(fresh);
            scheduleLivePackageRender();
        });

        function renderPackageHistorySessions(payload) {
            const select = document.getElementById('packageHistorySessionSelect');
            const meta = document.getElementById('packageHistoryMeta');
            if (!select || !meta) return;
            const prev = select.value;
            packageHistorySessions = payload.sessions || [];
            select.innerHTML = '';
            if (packageHistorySessions.length === 0) {
                packageHistoryLoadedRows = [];
                packageHistoryOffset = 0;
                packageHistoryHasMore = false;
                updatePackageHistoryLoadMoreButton();
                const opt = document.createElement('option');
                opt.value = '';
                opt.textContent = 'No saved sessions';
                select.appendChild(opt);
                meta.textContent = 'No saved package-log sessions yet.';
                document.getElementById('packageHistoryTableBody').innerHTML = '';
                return;
            }
            packageHistorySessions.forEach((s, idx) => {
                const opt = document.createElement('option');
                opt.value = String(s.id);
                opt.textContent = `#${s.id} - ${s.package_id} - ${s.started_label}`;
                if ((!prev && idx === 0) || prev === String(s.id)) opt.selected = true;
                select.appendChild(opt);
            });
            const current = packageHistorySessions.find(s => String(s.id) === select.value) || packageHistorySessions[0];
            if (current) {
                meta.textContent = `Selected: ${current.package_id} | Started: ${current.started_label} | Status: ${current.status} | Rows: ${current.row_count}`;
            }
        }

        function getPackageHistoryRowKey(row) {
            return [row.time_display || '', row.device_name || row.device_id || '', row.tag || '', row.raw_log || row.message || ''].join('||');
        }

        function renderPackageHistoryRows(rows, append = false) {
            const tbody = document.getElementById('packageHistoryTableBody');
            if (!tbody) return;
            // Identical lines in one second are separate records: show them all.
            const uniqueRows = Array.isArray(rows) ? rows : [];
            if ((!uniqueRows || uniqueRows.length === 0) && !append) {
                tbody.innerHTML = '<tr><td colspan="4" class="py-3 px-2 text-xs text-gray-500">No saved logs found for this filter.</td></tr>';
                return;
            }
            if (!uniqueRows || uniqueRows.length === 0) return;
            if (!append) tbody.innerHTML = '';
            const startIdx = append ? tbody.querySelectorAll('tr.package-history-row').length : 0;
            const html = uniqueRows.map((row, idx) => {
                const rowKey = getPackageHistoryRowKey(row);
                const selectedClass = selectedPackageHistoryRowKeys.has(rowKey) ? 'selected' : '';
                return `
                <tr class="package-history-row hover:bg-gray-50 ${selectedClass}" data-row-key="${encodeURIComponent(rowKey)}" data-row-index="${startIdx + idx}">
                    <td class="py-2 px-2 font-mono text-[11px] text-gray-700 align-top whitespace-nowrap">${escapeHTML(row.time_display || '')}</td>
                    <td class="py-2 px-2 text-[11px] text-gray-700 align-top whitespace-nowrap">${escapeHTML(row.device_name || row.device_id || '')}</td>
                    <td class="py-2 px-2 font-mono text-[11px] text-gray-700 align-top whitespace-nowrap max-w-[88px] w-[88px] overflow-hidden text-ellipsis" title="${escapeHTML(row.tag || '')}">${escapeHTML(row.tag || '')}</td>
                    <td class="py-2 px-2 font-mono text-[11px] text-gray-700 align-top whitespace-pre-wrap break-all">${escapeHTML(row.raw_log || row.message || '')}</td>
                </tr>
            `}).join('');
            if (append) tbody.insertAdjacentHTML('beforeend', html);
            else tbody.innerHTML = html;
        }

        function renderPackageHistoryPlatformSwitch() {
            document.querySelectorAll('#packageHistoryPlatformSwitch button').forEach(btn => {
                const on = btn.dataset.platform === packageHistoryPlatform;
                btn.classList.toggle('bg-indigo-600', on);
                btn.classList.toggle('text-white', on);
                btn.classList.toggle('bg-white', !on);
                btn.classList.toggle('text-slate-700', !on);
            });
        }
        function setPackageHistoryPlatform(platform, reload = true) {
            packageHistoryPlatform = platform === 'ios' ? 'ios' : 'android';
            renderPackageHistoryPlatformSwitch();
            renderHistoryQuickFilterOptions();
            if (!reload) return;
            const select = document.getElementById('packageHistorySessionSelect');
            if (select) select.value = '';
            packageHistoryLoadedRows = [];
            packageHistoryOffset = 0;
            packageHistoryHasMore = false;
            updatePackageHistoryLoadMoreButton();
            const tbody = document.getElementById('packageHistoryTableBody');
            if (tbody) tbody.innerHTML = '';
            loadPackageHistorySessions();
        }
        document.getElementById('packageHistoryPlatformSwitch')?.addEventListener('click', (e) => {
            const btn = e.target.closest('button[data-platform]');
            if (btn && btn.dataset.platform !== packageHistoryPlatform) setPackageHistoryPlatform(btn.dataset.platform);
        });

        function loadPackageHistorySessions() {
            fetch(`/api/package-log/sessions?limit=500&platform=${packageHistoryPlatform}`)
                .then(r => r.json())
                .then(data => {
                    if (!data.ok) throw new Error(data.error || 'failed_to_load_sessions');
                    renderPackageHistorySessions(data);
                    loadPackageHistoryMaintenance();
                })
                .catch(err => {
                    document.getElementById('packageHistoryMeta').textContent = `Failed to load sessions: ${err}`;
                });
        }

        function loadSelectedPackageHistory(append = false) {
            if (packageHistoryLoading) return;
            const select = document.getElementById('packageHistorySessionSelect');
            const keyword1 = document.getElementById('packageHistoryFilterInput')?.value || '';
            const keyword2 = document.getElementById('packageHistoryFilterInput2')?.value || '';
            const keyword3 = document.getElementById('packageHistoryFilterInput4')?.value || '';
            const tagKeyword = document.getElementById('packageHistoryFilterInput3')?.value || '';
            const quickId = document.getElementById('packageHistoryQuickFilter')?.value || '';
            if (!select || !select.value) {
                packageHistoryLoadedRows = [];
                packageHistoryOffset = 0;
                packageHistoryHasMore = false;
                updatePackageHistoryLoadMoreButton();
                renderPackageHistoryRows([]);
                return;
            }
            const offset = append ? packageHistoryOffset : 0;
            const query = new URLSearchParams({
                session_id: select.value,
                q1: keyword1,
                q2: keyword2,
                q3: tagKeyword,
                q4: keyword3,
                qf: quickId,
                qp: packageHistoryPlatform,
                offset: String(offset),
                limit: String(PACKAGE_HISTORY_PAGE_SIZE),
            });
            packageHistoryLoading = true;
            updatePackageHistoryLoadMoreButton();
            fetch(`/api/package-log/logs?${query.toString()}`)
                .then(r => r.json())
                .then(data => {
                    if (!data.ok) throw new Error(data.error || 'failed_to_load_logs');
                    const current = packageHistorySessions.find(s => String(s.id) === String(data.session_id));
                    const meta = document.getElementById('packageHistoryMeta');
                    if (!append) {
                        packageHistoryLoadedRows = [];
                        packageHistoryOffset = 0;
                        // A new filter on the same session keeps the selected rows
                        // and scrolls back to them; another session starts clean.
                        if (String(data.session_id) !== String(packageHistorySelectionSession)) {
                            clearPackageHistorySelection();
                        } else if (selectedPackageHistoryRowKeys.size) {
                            packageHistoryRevealPages = 0;
                            packageHistoryRevealPending = true;
                        }
                        packageHistorySelectionSession = data.session_id;
                    }
                    packageHistoryLoadedRows = append ? packageHistoryLoadedRows.concat(data.rows || []) : (data.rows || []);
                    packageHistoryOffset = packageHistoryLoadedRows.length;
                    packageHistoryHasMore = !!data.has_more;
                    updatePackageHistoryLoadMoreButton();
                    if (meta && current) {
                        const filters = [
                            keyword1 ? `text1:${keyword1}` : '',
                            keyword2 ? `text2:${keyword2}` : '',
                            keyword3 ? `text3:${keyword3}` : '',
                            tagKeyword ? `tag:${tagKeyword}` : '',
                            quickId ? `quick:${(historyQuickFilters().find(f => f.id === quickId) || {}).name || quickId}` : '',
                        ].filter(Boolean).join(' | ');
                        meta.textContent = `Selected: ${current.package_id} | Started: ${current.started_label} | Status: ${current.status} | Showing: ${packageHistoryLoadedRows.length} / ${data.total_rows}${filters ? ` | Filter: ${filters}` : ''}`;
                    }
                    renderPackageHistoryRows(data.rows || [], append);
                })
                .catch(err => {
                    document.getElementById('packageHistoryMeta').textContent = `Failed to load saved logs: ${err}`;
                    packageHistoryHasMore = false;
                    updatePackageHistoryLoadMoreButton();
                })
                .finally(() => {
                    packageHistoryLoading = false;
                    updatePackageHistoryLoadMoreButton();
                    if (packageHistoryRevealPending) revealSelectedPackageHistoryRow();
                });
        }

        // After a filter change, find the selected row in the new result: load
        // further pages if needed (bounded), then center it like the live table.
        const PACKAGE_HISTORY_REVEAL_MAX_PAGES = 25;
        let packageHistoryRevealPending = false;
        let packageHistoryRevealPages = 0;
        let packageHistorySelectionSession = null;
        function revealSelectedPackageHistoryRow() {
            const rows = Array.from(document.querySelectorAll('#packageHistoryTableBody tr.package-history-row'));
            const match = rows.find(r => {
                try { return selectedPackageHistoryRowKeys.has(decodeURIComponent(r.getAttribute('data-row-key') || '')); } catch (err) { return false; }
            });
            if (match) {
                packageHistoryRevealPending = false;
                historySelectionAnchor = parseInt(match.getAttribute('data-row-index') || '0', 10);
                match.scrollIntoView({ block: 'center' });
                return;
            }
            if (packageHistoryHasMore && packageHistoryRevealPages < PACKAGE_HISTORY_REVEAL_MAX_PAGES) {
                packageHistoryRevealPages += 1;
                loadSelectedPackageHistory(true);
                return;
            }
            packageHistoryRevealPending = false;
        }

        function exportSelectedPackageHistory(filteredOnly = true) {
            const select = document.getElementById('packageHistorySessionSelect');
            const keyword1 = document.getElementById('packageHistoryFilterInput')?.value || '';
            const keyword2 = document.getElementById('packageHistoryFilterInput2')?.value || '';
            const keyword3 = document.getElementById('packageHistoryFilterInput4')?.value || '';
            const tagKeyword = document.getElementById('packageHistoryFilterInput3')?.value || '';
            const quickId = document.getElementById('packageHistoryQuickFilter')?.value || '';
            if (!select || !select.value) {
                alert('Please select a recorded session first.');
                return;
            }
            fetch('/api/package-log/export', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({
                    session_id: Number(select.value),
                    q1: filteredOnly ? keyword1 : '',
                    q2: filteredOnly ? keyword2 : '',
                    q3: filteredOnly ? tagKeyword : '',
                    q4: filteredOnly ? keyword3 : '',
                    qf: filteredOnly ? quickId : '',
                    qp: packageHistoryPlatform,
                    filtered_only: filteredOnly,
                }),
            })
                .then(r => r.json())
                .then(data => {
                    if (data.cancelled) return;
                    if (!data.ok) throw new Error(data.error || 'failed_to_export_logs');
                    alert(`Exported ${data.row_count} rows to:\n${data.path}`);
                })
                .catch(err => {
                    alert(`Failed to export recorded log: ${err}`);
                });
        }

        function clearAllRecordedPackageHistory() {
            const confirmed = confirm('Clear all recorded package logs from the database? This cannot be undone.');
            if (!confirmed) return;
            fetch('/api/package-log/clear', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ clear_all: true }),
            })
                .then(r => r.json())
                .then(data => {
                    if (!data.ok) throw new Error(data.error || 'failed_to_clear_package_logs');
                    packageHistorySessions = [];
                    const select = document.getElementById('packageHistorySessionSelect');
                    if (select) {
                        select.innerHTML = '<option value="">No saved sessions</option>';
                    }
                    packageHistoryLoadedRows = [];
                    packageHistoryOffset = 0;
                    packageHistoryHasMore = false;
                    updatePackageHistoryLoadMoreButton();
                    document.getElementById('packageHistoryFilterInput').value = '';
                    document.getElementById('packageHistoryFilterInput2').value = '';
                    document.getElementById('packageHistoryFilterInput3').value = '';
                    document.getElementById('packageHistoryFilterInput4').value = '';
                    document.getElementById('packageHistoryQuickFilter').value = '';
                    document.getElementById('packageHistoryMeta').textContent = 'No saved package-log sessions yet.';
                    renderPackageHistoryRows([]);
                    alert(`Cleared ${data.deleted_sessions} session(s) and ${data.deleted_rows} log row(s).`);
                })
                .catch(err => {
                    alert(`Failed to clear recorded logs: ${err}`);
                });
        }

        function clearRecordedPackageHistoryFilters(reload = true) {
            const filter1 = document.getElementById('packageHistoryFilterInput');
            const filter2 = document.getElementById('packageHistoryFilterInput2');
            const filter3 = document.getElementById('packageHistoryFilterInput3');
            const filter4 = document.getElementById('packageHistoryFilterInput4');
            if (filter1) filter1.value = '';
            if (filter2) filter2.value = '';
            if (filter3) filter3.value = '';
            if (filter4) filter4.value = '';
            const quickSelect = document.getElementById('packageHistoryQuickFilter');
            if (quickSelect) quickSelect.value = '';
            if (reload) loadSelectedPackageHistory(false);
        }

        // --- JSON Modal Handler ---
        document.body.addEventListener('click', (e) => {
            if (e.target && e.target.classList.contains('view-json-btn')) {
                const jsonData = e.target.getAttribute('data-json'); // Use getAttribute for safety
                try {
                    const parsed = JSON.parse(jsonData);
                    jsonContent.textContent = JSON.stringify(parsed, null, 2);
                    jsonModal.classList.remove('hidden');
                } catch(err) { 
                    console.error(err);
                    alert('Invalid JSON data. Check console for details.'); 
                }
            }
        });
        closeJsonModal.addEventListener('click', () => jsonModal.classList.add('hidden'));
        closeLogDetailModal.addEventListener('click', () => logDetailModal.classList.add('hidden'));

        // --- Log Detail Modal (Package Log) ---
        let selectedPackageHistoryRowKeys = new Set();
        let isSelectingHistoryRows = false;
        let historyDragStartIndex = null;
        let historySelectionAnchor = null;
        const PACKAGE_HISTORY_PAGE_SIZE = 2000;
        let packageHistoryLoadedRows = [];
        let packageHistoryOffset = 0;
        let packageHistoryHasMore = false;
        let packageHistoryLoading = false;

        function updatePackageHistoryLoadMoreButton() {
            const btn = document.getElementById('loadMorePackageHistoryBtn');
            if (!btn) return;
            btn.classList.toggle('hidden', !packageHistoryHasMore);
            btn.disabled = !packageHistoryHasMore || packageHistoryLoading;
            btn.textContent = packageHistoryLoading ? 'Loading...' : 'Load More';
        }

        function getSelectedPackageRows() {
            // Live rows are data objects (most selected rows are not in the
            // DOM with a virtualized table).  Keep the on-screen order.
            if (selectedPackageRowKeys.size === 0) return [];
            const fromView = packageView.filter(row => selectedPackageRowKeys.has(getPackageRowKey(row)));
            if (fromView.length > 0) return fromView;
            return lastPackageLogs.filter(row => selectedPackageRowKeys.has(getPackageRowKey(row)));
        }

        function packageRowCellTexts(row) {
            if (row && typeof row.querySelectorAll === 'function') {
                return Array.from(row.querySelectorAll('td')).map(td => (td.textContent || '').trim());
            }
            return [row?.time_display || row?.time || '', row?.tag || '', row?.message || row?.log || '']
                .map(value => String(value).trim());
        }

        function getSelectedPackageHistoryRows() {
            const selected = Array.from(document.querySelectorAll('#packageHistoryTableBody tr.package-history-row.selected'));
            if (selected.length > 0) return selected;
            const allRows = Array.from(document.querySelectorAll('#packageHistoryTableBody tr.package-history-row'));
            const byKey = new Map();
            allRows.forEach(r => {
                const rawKey = r.getAttribute('data-row-key') || '';
                try { byKey.set(decodeURIComponent(rawKey), r); } catch {}
            });
            const fromKeys = [];
            selectedPackageHistoryRowKeys.forEach(k => {
                if (byKey.has(k)) fromKeys.push(byKey.get(k));
            });
            return fromKeys;
        }

        function clearPackageHistorySelection() {
            historySelectionAnchor = null;
            selectedPackageHistoryRowKeys.clear();
            document.querySelectorAll('#packageHistoryTableBody tr.package-history-row.selected').forEach(r => r.classList.remove('selected'));
            isSelectingHistoryRows = false;
            historyDragStartIndex = null;
        }

        function getActiveSelectedLogRows() {
            if (packageHistoryModal && !packageHistoryModal.classList.contains('hidden')) {
                const historyRows = getSelectedPackageHistoryRows();
                if (historyRows.length > 0) return historyRows;
            }
            return getSelectedPackageRows();
        }

        function getRowText(row) {
            return packageRowCellTexts(row).join(' ');
        }

        function getRowMessageText(row) {
            if (row && typeof row.querySelector === 'function') {
                const msgCell = row.querySelector('td.col-message');
                return (msgCell ? msgCell.textContent : '').trim();
            }
            return String(row?.message || row?.log || '').trim();
        }

        let logDetailRawText = '';
        let logDetailIsJsonView = false;

        function openLogDetailModal(rows) {
            const lines = rows.map(getRowText);
            logDetailRawText = lines.join('\\n');
            logDetailIsJsonView = false;
            logDetailContent.textContent = logDetailRawText;
            // Always above Recorded Logs / session search (z 50-60) and the
            // quick filter editor (70); equal z-index stacking differs between
            // the Windows and macOS webviews.
            logDetailModal.style.zIndex = '80';
            logDetailModal.classList.remove('hidden');
        }

        function extractJsonFromText(text) {
            if (!text) return null;
            const starts = [];
            for (let i = 0; i < text.length; i++) {
                const ch = text[i];
                if (ch === '{' || ch === '[') starts.push(i);
            }
            for (const start of starts) {
                let openBraces = 0;
                let openBrackets = 0;
                for (let i = start; i < text.length; i++) {
                    const ch = text[i];
                    if (ch === '{') openBraces++;
                    if (ch === '}') openBraces--;
                    if (ch === '[') openBrackets++;
                    if (ch === ']') openBrackets--;
                    if (openBraces === 0 && openBrackets === 0 && i > start) {
                        const candidate = text.slice(start, i + 1);
                        try {
                            JSON.parse(candidate);
                            return candidate;
                        } catch (e) {}
                        break;
                    }
                }
            }
            return null;
        }

        function extractEventName(text) {
            if (!text) return '';
            const m = text.match(/with\\s+name\\s+([\\w\\.:-]+)/i);
            if (m && m[1]) return m[1];
            return '';
        }

        function extractHeaderBeforeJson(text) {
            if (!text) return '';
            const idx = text.indexOf('{');
            if (idx === -1) return '';
            let header = text.slice(0, idx).trim();
            // Remove leading time/tag/prefix if present
            const i1 = header.indexOf('] : ');
            if (i1 !== -1) header = header.slice(i1 + 4).trim();
            const i2 = header.indexOf('] ');
            if (i2 !== -1) header = header.slice(i2 + 2).trim();
            return header;
        }

        // The logcat header ("10-28 14:51:52.553 14638 14787 I Unity   : ") in
        // a raw line; the message after it is what a split log continues.
        const LOGCAT_HEADER_PATTERN = /\\d{2}-\\d{2}\\s+\\d{2}:\\d{2}:\\d{2}\\.\\d+\\s+\\d+\\s+\\d+\\s+[VDIWEFA]\\s+[^:]*?:\\s/;
        // iOS syslog: "Oct 21 14:04:41 iPhone-12 CatRestaurant(UnityFramework)[508] <Notice>: "
        const IOS_SYSLOG_HEADER_PATTERN = /[A-Z][a-z]{2}\\s+\\d{1,2}\\s+\\d{2}:\\d{2}:\\d{2}(?:\\.\\d+)?\\s+\\S+\\s+[^\\s\\[]+\\[\\d+\\]\\s+<\\w+>:\\s/;
        const LOG_JOIN_MAX_LINES = 40;

        // iOS syslog writes a backslash as the octal escape \\134, so an escaped
        // quote inside a JSON string (\\") arrives as \\134". Decode it before
        // reading JSON; the raw log shown to the user keeps the original text.
        // Nothing else is converted: every other escape (\\M-b, \\M^@...) is shown exactly as
        // the phone logged it. Its backslash is held by LOG_BACKSLASH while the JSON is
        // read (it is not a JSON escape) and put back by restoreLogBackslashes.
        const LOG_BACKSLASH = '\\uE000';
        function decodeIosSyslogEscapes(text) {
            const source = String(text || '');
            // With \\134 in the line, any other backslash is an iOS escape too.
            const pattern = source.includes('\\\\134') ? /\\\\134|\\\\/g : /\\\\(?=M[-^])/g;
            return source.replace(pattern, part => part === '\\\\134' ? '\\\\' : LOG_BACKSLASH);
        }
        function restoreLogBackslashes(text) {
            return String(text || '').split(LOG_BACKSLASH).join('\\\\');
        }

        function logMessageCore(text) {
            const match = LOGCAT_HEADER_PATTERN.exec(text || '') || IOS_SYSLOG_HEADER_PATTERN.exec(text || '');
            return match ? text.slice(match.index + match[0].length) : (text || '');
        }

        // Where JSON starts: a "{" or a "[" that opens data, not a "[Tag]" or
        // "[[Firebase,RemoteConfig]]" prefix (a "[" must be followed by a JSON value).
        const JSON_START_PATTERN = /\\{|\\[(?=\\s*(?:[{"\\d\\]-]|true\\b|false\\b|null\\b|\\[\\s*(?:[\\[{"\\d\\]-]|true\\b|false\\b|null\\b)))/;

        // Continuation rows may repeat only the tag ("[[Firebase,RemoteConfig]] ")
        // and not the rest of the first row's prefix: drop that shared tag head.
        function stripSharedTagHead(part, prefix) {
            let k = 0;
            while (k < prefix.length && k < part.length && prefix[k] === part[k]) k++;
            const cut = part.slice(0, k).lastIndexOf(' ');
            if (cut <= 0) return part;
            const head = part.slice(0, cut).trimEnd();
            return /[\\]:]$/.test(head) ? part.slice(cut + 1) : part;
        }

        // True when the first JSON object/array in the text never closes: the
        // log was cut (logcat splits long messages into several lines).
        function jsonLooksTruncated(text) {
            const start = text.search(JSON_START_PATTERN);
            if (start < 0) return false;
            let depth = 0, inString = false, escaped = false;
            for (let i = start; i < text.length; i++) {
                const ch = text[i];
                if (inString) {
                    if (escaped) escaped = false;
                    else if (ch === '\\\\') escaped = true;
                    else if (ch === '"') inString = false;
                    continue;
                }
                if (ch === '"') inString = true;
                else if (ch === '{' || ch === '[') depth++;
                else if (ch === '}' || ch === ']') { depth--; if (depth === 0) return false; }
            }
            return true;
        }

        // Group consecutive rows of one split log: each continuation repeats the
        // text before the JSON (e.g. "[RemoteConfig] ...->Get: "), which is dropped
        // before joining. Rows that are complete on their own stay single.
        function groupSplitLogRows(rows) {
            const groups = [];
            for (let i = 0; i < rows.length; i++) {
                const line = getRowText(rows[i]);
                const first = decodeIosSyslogEscapes(logMessageCore(getRowMessageText(rows[i]) || line));
                const group = { rows: [rows[i]], lines: [line], text: first };
                if (jsonLooksTruncated(first)) {
                    const prefix = first.slice(0, first.search(JSON_START_PATTERN));
                    let joined = first, j = i + 1;
                    while (j < rows.length && j - i < LOG_JOIN_MAX_LINES) {
                        const nextLine = getRowText(rows[j]);
                        let part = decodeIosSyslogEscapes(logMessageCore(getRowMessageText(rows[j]) || nextLine));
                        if (prefix.trim() && part.startsWith(prefix)) part = part.slice(prefix.length);
                        else if (prefix.trim() && part.trimStart().startsWith(prefix.trim())) part = part.trimStart().slice(prefix.trim().length).trimStart();
                        else if (prefix.trim()) part = stripSharedTagHead(part, prefix);
                        joined += part;
                        group.rows.push(rows[j]);
                        group.lines.push(nextLine);
                        j++;
                        if (!jsonLooksTruncated(joined)) break;
                    }
                    if (!jsonLooksTruncated(joined) && extractJsonFromText(joined)) {
                        group.text = joined;
                        i = j - 1;
                    } else {
                        group.rows = [rows[i]];
                        group.lines = [line];
                    }
                }
                groups.push(group);
            }
            return groups;
        }

        // Values like "_currentValueString" hold JSON as an escaped string: parse
        // those too, so the whole config reads as one tree.
        function expandNestedJson(value, depth = 0) {
            if (depth > 8) return value;
            if (typeof value === 'string') {
                const trimmed = value.trim();
                if ((trimmed.startsWith('{') && trimmed.endsWith('}')) || (trimmed.startsWith('[') && trimmed.endsWith(']'))) {
                    try { return expandNestedJson(JSON.parse(trimmed), depth + 1); } catch (e) {}
                }
                return value;
            }
            if (Array.isArray(value)) return value.map(item => expandNestedJson(item, depth + 1));
            if (value && typeof value === 'object') {
                const out = {};
                Object.keys(value).forEach(key => { out[key] = expandNestedJson(value[key], depth + 1); });
                return out;
            }
            return value;
        }

        function convertSelectedLogsToJson() {
            if (logDetailIsJsonView) {
                logDetailContent.textContent = logDetailRawText;
                logDetailIsJsonView = false;
                return;
            }
            const rows = getActiveSelectedLogRows();
            if (rows.length === 0) return;
            const outputs = groupSplitLogRows(rows).map((group, idx) => {
                const line = group.lines.join('\\n');
                const joinedNote = group.rows.length > 1 ? `, joined ${group.rows.length} lines` : '';
                const jsonStr = extractJsonFromText(group.text);
                const evt = extractEventName(line);
                const headerLine = extractHeaderBeforeJson(line);
                if (jsonStr) {
                    try {
                        const parsed = expandNestedJson(JSON.parse(jsonStr));
                        const pretty = restoreLogBackslashes(JSON.stringify(parsed, null, 2));
                        const metaLines = [];
                        if (headerLine) metaLines.push(`context: ${headerLine}`);
                        else if (evt) metaLines.push(`event_name: ${evt}`);
                        metaLines.push('');
                        metaLines.push('raw_log:');
                        metaLines.push(line);
                        metaLines.push('');
                        metaLines.push('extracted_json:');
                        metaLines.push(pretty);
                        return `--- #${idx + 1} (JSON${joinedNote}) ---\\n${metaLines.join('\\n')}`;
                    } catch (e) {
                        return `--- #${idx + 1} ---\\n${line}`;
                    }
                }
                return `--- #${idx + 1} ---\\n${line}`;
            });
            logDetailContent.textContent = outputs.join('\\n\\n');
            logDetailIsJsonView = true;
        }

        convertLogJsonBtn.addEventListener('click', convertSelectedLogsToJson);

        document.getElementById('packageLogTableBody').addEventListener('dblclick', (e) => {
            const row = e.target.closest('tr.package-log-row');
            if (!row) return;
            isSelectingRows = false;
            dragStartIndex = null;
            // Ensure clicked row is included
            const rawKey = row.getAttribute('data-row-key') || '';
            try { selectedPackageRowKeys.add(decodeURIComponent(rawKey)); } catch {}
            const selected = getActiveSelectedLogRows();
            const rowsToShow = selected.length > 0 ? selected : [row];
            openLogDetailModal(rowsToShow);
        });

        document.addEventListener('keydown', (e) => {
            if (e.key !== 'Enter') return;
            const selected = getActiveSelectedLogRows();
            if (selected.length === 0) return;
            openLogDetailModal(selected);
        });
        
        // --- Device Status ---
        socket.on('device_status', (status) => {
            // A discovery pass started on the previous platform can finish
            // after a switch. Ignore that late status instead of overwriting
            // the new platform with an old Waiting/device list.
            const statusPlatform = status?.platform === 'ios'
                ? 'ios'
                : status?.platform === 'android'
                    ? 'android'
                    : '';
            // Every current backend status is platform-tagged. Reject legacy
            // or malformed payloads so an iOS list can never be rendered in
            // the Android view (or vice versa).
            if (!statusPlatform || statusPlatform !== activePlatform) return;
            const currentFilter = deviceFilter.value;
            deviceFilter.innerHTML = '<option value="all">All Devices</option>';
            const devices = Array.isArray(status.connected_devices)
                ? status.connected_devices.filter(d => !d.platform || d.platform === statusPlatform)
                : [];
            if (devices.length > 0) {
                devices.forEach(d => {
                    const opt = document.createElement('option');
                    opt.value = d.id; opt.textContent = d.display_name || d.name || d.id;
                    deviceFilter.appendChild(opt);
                });
            }
            // Restore selection if exists
            if ([...deviceFilter.options].some(o => o.value === currentFilter)) {
                deviceFilter.value = currentFilter;
                selectedDevice = currentFilter;
            } else {
                resetSelectedDeviceFilter();
            }

            if (devices.length > 0) {
                 deviceListEl.innerHTML = '<ul class="list-disc list-inside text-left">' + 
                    devices.map(d => `<li class="${escapeHTML(d.status_class || 'text-green-600')} font-semibold">${escapeHTML(d.display_name || d.name || d.id)}</li>`).join('') +
                    '</ul>';
            } else {
                deviceListEl.innerHTML = `<p class="text-orange-500">${status.message || 'Waiting...'}</p>`;
            }
        });

        // --- Devices popup: known devices, add an ID + name, rename, remove ---
        const deviceNamesModal = document.getElementById('deviceNamesModal');
        let deviceNameRows = [];
        function setDeviceNamesMessage(text, ok = false) {
            const el = document.getElementById('deviceNamesMessage');
            el.textContent = text;
            el.className = `text-xs mb-2 ${ok ? 'text-green-600' : 'text-red-600'}`;
        }
        function renderDeviceNames(devices) {
            deviceNameRows = Array.isArray(devices) ? devices : [];
            document.getElementById('deviceNamesBody').innerHTML = deviceNameRows.map((d, i) => `
                <tr class="border-b">
                    <td class="py-2 px-3 font-semibold text-gray-800">${d.name ? escapeHTML(d.name) : '<span class="text-orange-500 font-normal">Chưa có tên</span>'}</td>
                    <td class="px-3 font-mono text-xs text-gray-600 break-all">${escapeHTML(d.id)}</td>
                    <td class="px-3 text-gray-600">${d.platform === 'ios' ? 'iOS' : 'Android'}</td>
                    <td class="px-3 whitespace-nowrap text-gray-600">${d.shared ? 'Chung' : (d.name ? '<span class="text-orange-500">Chưa chung, bấm Sửa tên rồi Lưu</span>' : '-')}</td>
                    <td class="px-3 whitespace-nowrap ${d.connected ? 'text-green-600 font-semibold' : 'text-gray-400'}">${d.connected ? 'Đang kết nối' : '-'}</td>
                    <td class="px-3 whitespace-nowrap text-right">
                        <button type="button" data-device-edit="${i}" class="text-xs font-semibold text-indigo-600 hover:underline">${d.name ? 'Sửa tên' : 'Đặt tên'}</button>
                        ${d.name ? `<button type="button" data-device-delete="${i}" class="ml-3 text-xs font-semibold text-red-600 hover:underline" title="Xóa khỏi danh sách chung của cả team">Xóa</button>` : ''}
                    </td>
                </tr>`).join('');
        }
        async function requestDeviceNames(url, body) {
            const saveBtn = document.getElementById('deviceNameSave');
            if (body) {
                if (saveBtn.disabled) return false;
                saveBtn.disabled = true;
                saveBtn.textContent = 'Đang lưu...';
                setDeviceNamesMessage('');
            }
            const options = body
                ? { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) }
                : { cache: 'no-store' };
            try {
                const data = await (await fetch(url, options)).json();
                if (!data.ok) { setDeviceNamesMessage(data.error || 'Không lưu được.'); return false; }
                renderDeviceNames(data.devices);
                return true;
            } catch (e) {
                setDeviceNamesMessage('Không kết nối được với tool.');
                return false;
            } finally {
                if (body) { saveBtn.disabled = false; saveBtn.textContent = 'Lưu'; }
            }
        }
        document.getElementById('openDeviceNamesBtn').addEventListener('click', () => {
            document.getElementById('deviceNamesForm').reset();
            document.getElementById('deviceNamePlatform').value = activePlatform === 'ios' ? 'ios' : 'android';
            setDeviceNamesMessage('');
            deviceNamesModal.classList.remove('hidden');
            // Show the known list at once, then the newest shared list.
            requestDeviceNames('/api/devices/names').then(ok => ok && requestDeviceNames('/api/devices/names?refresh=1'));
        });
        document.getElementById('closeDeviceNamesModal').addEventListener('click', () => deviceNamesModal.classList.add('hidden'));
        document.getElementById('deviceNamesForm').addEventListener('submit', async (e) => {
            e.preventDefault();
            const name = document.getElementById('deviceNameText').value;
            const saved = await requestDeviceNames('/api/devices/names', {
                platform: document.getElementById('deviceNamePlatform').value,
                id: document.getElementById('deviceNameId').value,
                name,
            });
            if (!saved) return;
            document.getElementById('deviceNameId').value = '';
            document.getElementById('deviceNameText').value = '';
            setDeviceNamesMessage(`Đã lưu ${name.trim()} cho cả team.`, true);
        });
        document.getElementById('deviceNamesBody').addEventListener('click', async (e) => {
            const edit = e.target.closest('[data-device-edit]');
            const remove = e.target.closest('[data-device-delete]');
            const row = deviceNameRows[Number(edit?.dataset.deviceEdit ?? remove?.dataset.deviceDelete)];
            if (!row) return;
            if (edit) {
                document.getElementById('deviceNamePlatform').value = row.platform;
                document.getElementById('deviceNameId').value = row.id;
                const input = document.getElementById('deviceNameText');
                input.value = row.name;
                input.focus();
                input.select();
                setDeviceNamesMessage('');
            } else if (confirm(`Xóa ${row.name} khỏi danh sách${row.shared ? ' chung của cả team' : ''}?`)
                && await requestDeviceNames('/api/devices/names/delete', { id: row.id })) {
                setDeviceNamesMessage(`Đã xóa ${row.name}.`, true);
            }
        });

        socket.on('platform_status', (status) => {
            const platform = status?.platform === 'ios' ? 'ios' : 'android';
            const platformChanged = activePlatform !== platform;
            activePlatform = platform;
            if (platformBtn) platformBtn.textContent = `Platform: ${platformLabel(platform)}`;
            if (platformChanged) resetDeviceStatusUi(platform);
            if (platformChanged) refreshConfigCheckForPlatform();
            syncPlatformUi();
            if (platform === 'ios') {
                installationIdState = {
                    device_id: '',
                    device_name: '',
                    package_id: '',
                    game_code: '',
                    installation_id: '',
                    platform,
                };
                renderInstallationIdPanel();
            }
        });

        socket.on('installation_id_status', (status) => {
            if (
                selectedDevice !== 'all' &&
                status?.device_id &&
                status.device_id !== selectedDevice
            ) {
                return;
            }
            installationIdState = {
                device_id: status?.device_id || '',
                device_name: status?.device_name || '',
                package_id: status?.package_id || '',
                game_code: status?.game_code || '',
                installation_id: status?.installation_id || '',
                platform: status?.platform || activePlatform || 'android',
            };
            renderInstallationIdPanel();
        });
        
        // --- FIXED: Trigger refresh on device change to update all tables including callback
        deviceFilter.addEventListener('change', (e) => { 
            selectedDevice = e.target.value; 
            installationIdState = {
                device_id: '',
                device_name: '',
                package_id: '',
                game_code: '',
                installation_id: '',
                platform: activePlatform || 'android',
            };
            renderInstallationIdPanel();
            socket.emit('refresh_request'); 
            renderCallbackTable(); // Trigger client-side re-render immediately
            renderAdRevenueTable();
            renderPriceRotationTable();
            renderDefaultAdEventMatrix();
        });

        // --- Specific Tab Logic ---
        function setValidationButtonState(isActive) {
            const btn = document.getElementById('startValidationBtn');
            if (!btn) return;
            if (isActive) {
                btn.textContent = 'Stop';
                btn.className = 'bg-red-500 hover:bg-red-600 text-white font-semibold text-xs px-4 rounded-lg h-9';
            } else {
                btn.textContent = 'Start Checking';
                btn.className = 'bg-indigo-600 hover:bg-indigo-700 text-white font-semibold text-xs px-4 rounded-lg h-9';
            }
        }

        document.getElementById('startValidationBtn').addEventListener('click', () => {
            const btn = document.getElementById('startValidationBtn');
            const isStarting = btn && btn.textContent === 'Start Checking';
            if (isStarting) socket.emit('start_validation', []);
            else socket.emit('stop_validation');
        });

        document.getElementById('clearValidatorFilterBtn')?.addEventListener('click', () => {
            const eventInput = document.getElementById('validatorEventFilterInput');
            const rawInput = document.getElementById('validatorRawFilterInput');
            if (eventInput) eventInput.value = '';
            if (rawInput) rawInput.value = '';
            const allRadio = document.querySelector('input[name="validatorSourceFilter"][value="all"]');
            if (allRadio) allRadio.checked = true;
            renderValidatorTable(validator_results_cache);
        });
        
        document.getElementById('validatorEventFilterInput').addEventListener('input', () => {
            renderValidatorTable(validator_results_cache);
        });
        document.getElementById('validatorRawFilterInput').addEventListener('input', () => {
            renderValidatorTable(validator_results_cache);
        });

        document.querySelectorAll('input[name="validatorSourceFilter"]').forEach(r => {
            r.addEventListener('change', () => renderValidatorTable(validator_results_cache));
        });

        socket.on('validator_status', (data) => {
            setValidationButtonState(!!(data && data.active));
        });

        const specificEventInput = document.getElementById('specificEventInput');
        const specificParamInput = document.getElementById('specificParamInput');
        const updateSpecific = () => {
            socket.emit('update_specific_filter', {
                eventNames: specificEventInput.value.split('\\n').filter(p => p.trim()),
                params: []
            });
            renderSpecificEventTable();
        };
        specificEventInput.addEventListener('input', updateSpecific);
        specificParamInput.addEventListener('input', renderSpecificEventTable);
        document.querySelectorAll('input[name="specificSourceFilter"]').forEach(r => {
            r.addEventListener('change', () => renderSpecificEventTable());
        });
        
        document.getElementById('adRevenueFilterInput').addEventListener('input', renderAdRevenueTable);
        document.querySelectorAll('input[name="adRevenueSourceFilter"]').forEach(r => r.addEventListener('change', renderAdRevenueTable));
        let packageFilterRenderTimer = null;
        const schedulePackageRender = () => {
            clearTimeout(packageFilterRenderTimer);
            packageFilterRenderTimer = setTimeout(() => renderPackageLogTable(true), 120);
        };
        document.getElementById('packageFilterInput').addEventListener('input', schedulePackageRender);
        document.getElementById('packageFilterInput2').addEventListener('input', schedulePackageRender);
        document.getElementById('packageFilterInput3').addEventListener('input', schedulePackageRender);
        // One click empties every typed filter and goes back to the All quick filter.
        document.getElementById('clearPackageFiltersBtn')?.addEventListener('click', () => {
            ['packageTagFilterInput', 'packageFilterInput', 'packageFilterInput2', 'packageFilterInput3'].forEach(id => {
                const input = document.getElementById(id);
                if (input) input.value = '';
            });
            const allOpt = document.querySelector('input[name="tagQuickFilter"][value=""]');
            if (allOpt) allOpt.checked = true;
            renderPackageLogTable(true);
        });
        document.getElementById('packageTagFilterInput').addEventListener('input', () => {
            const allOpt = document.querySelector('input[name="tagQuickFilter"][value=""]');
            if (allOpt) allOpt.checked = true;
            schedulePackageRender();
        });
        document.getElementById('packageQuickFilterPanel')?.addEventListener('change', (e) => {
            if (e.target?.name !== 'tagQuickFilter') return;
            // Choosing a quick filter starts a fresh search: clear the typed filters.
            ['packageTagFilterInput', 'packageFilterInput', 'packageFilterInput2', 'packageFilterInput3'].forEach(id => {
                const input = document.getElementById(id);
                if (input) input.value = '';
            });
            renderPackageLogTable(true);
        });
        document.getElementById('packageFilterInput').addEventListener('keydown', (e) => {
            if (e.key === 'Enter') { e.preventDefault(); renderPackageLogTable(true); }
        });
        document.getElementById('packageFilterInput3').addEventListener('keydown', (e) => {
            if (e.key === 'Enter') { e.preventDefault(); renderPackageLogTable(true); }
        });
        document.getElementById('packageFilterInput2').addEventListener('keydown', (e) => {
            if (e.key === 'Enter') { e.preventDefault(); renderPackageLogTable(true); }
        });
        document.getElementById('packageTagFilterInput').addEventListener('keydown', (e) => {
            if (e.key === 'Enter') { e.preventDefault(); renderPackageLogTable(true); }
        });
        document.getElementById('showErrorsOnly').addEventListener('change', () => renderPackageLogTable(true));
        document.getElementById('showWarningsOnly').addEventListener('change', () => renderPackageLogTable(true));
        document.getElementById('loadPackageHistoryBtn').addEventListener('click', () => loadSelectedPackageHistory(false));
        document.getElementById('loadMorePackageHistoryBtn').addEventListener('click', () => loadSelectedPackageHistory(true));
        document.getElementById('exportPackageHistoryFilteredBtn').addEventListener('click', () => exportSelectedPackageHistory(true));
        document.getElementById('exportPackageHistoryAllBtn').addEventListener('click', () => exportSelectedPackageHistory(false));
        document.getElementById('refreshPackageSessionsBtn').addEventListener('click', loadPackageHistorySessions);
        document.getElementById('clearPackageHistoryBtn').addEventListener('click', clearAllRecordedPackageHistory);
        document.getElementById('clearPackageHistoryFiltersBtn').addEventListener('click', () => clearRecordedPackageHistoryFilters(true));
        document.getElementById('packageHistorySessionSelect').addEventListener('change', () => {
            clearRecordedPackageHistoryFilters(false);
            loadSelectedPackageHistory(false);
        });
        document.getElementById('packageHistoryFilterInput').addEventListener('keydown', (e) => {
            if (e.key === 'Enter') {
                e.preventDefault();
                loadSelectedPackageHistory(false);
            }
        });
        document.getElementById('packageHistoryFilterInput4').addEventListener('keydown', (e) => {
            if (e.key === 'Enter') {
                e.preventDefault();
                loadSelectedPackageHistory(false);
            }
        });
        document.getElementById('packageHistoryFilterInput2').addEventListener('keydown', (e) => {
            if (e.key === 'Enter') {
                e.preventDefault();
                loadSelectedPackageHistory(false);
            }
        });
        document.getElementById('packageHistoryQuickFilter')?.addEventListener('change', () => {
            ['packageHistoryFilterInput', 'packageHistoryFilterInput2', 'packageHistoryFilterInput3', 'packageHistoryFilterInput4'].forEach(id => {
                const input = document.getElementById(id);
                if (input) input.value = '';
            });
            loadSelectedPackageHistory(false);
        });
        document.getElementById('packageHistoryFilterInput3').addEventListener('keydown', (e) => {
            if (e.key === 'Enter') {
                e.preventDefault();
                loadSelectedPackageHistory(false);
            }
        });
        const packageHistoryModal = document.getElementById('packageHistoryModal');
        const openPackageHistoryBtn = document.getElementById('openPackageHistoryBtn');
        const closePackageHistoryModal = document.getElementById('closePackageHistoryModal');
        openPackageHistoryBtn?.addEventListener('click', () => {
            packageHistoryModal?.classList.remove('hidden');
            clearRecordedPackageHistoryFilters(false);
            setPackageHistoryPlatform(activePlatform, false);
            loadPackageHistorySessions();
        });
        closePackageHistoryModal?.addEventListener('click', () => {
            packageHistoryModal?.classList.add('hidden');
        });
        packageHistoryModal?.addEventListener('click', (e) => {
            if (e.target === packageHistoryModal) {
                clearPackageHistorySelection();
                packageHistoryModal.classList.add('hidden');
                return;
            }
            // A drag across rows ends with a click on the table body itself (the
            // rows' common parent), so only a click outside the rows clears them.
            // Filters, buttons and inputs keep the selection (as in the live
            // table), so a row picked in a filtered view can be followed into
            // the full log after Clear filter.
            if (e.target.closest('button, input, select, textarea, label, a')) return;
            if (!e.target.closest('#packageHistoryTableBody') && !e.target.closest('#logDetailModal')) {
                clearPackageHistorySelection();
            }
        });

        const packageHistoryTableWrap = document.getElementById('packageHistoryTableWrap');
        packageHistoryTableWrap?.addEventListener('scroll', () => {
            if (!packageHistoryHasMore || packageHistoryLoading) return;
            const remaining = packageHistoryTableWrap.scrollHeight - packageHistoryTableWrap.scrollTop - packageHistoryTableWrap.clientHeight;
            if (remaining < 120) {
                loadSelectedPackageHistory(true);
            }
        });

        // Only switching or clearing sessions drops the selection; filters keep it.
        ['packageHistorySessionSelect','refreshPackageSessionsBtn','clearPackageHistoryBtn','closePackageHistoryModal'].forEach(id => {
            document.getElementById(id)?.addEventListener('click', () => { clearPackageHistorySelection(); });
        });

        // --- Ctrl/Cmd+click adds or removes one row (Package Log and Recorded Log) ---
        let lastRowToggleAt = 0;
        function isRowToggleClick(e) {
            return (e.ctrlKey || e.metaKey) && !e.shiftKey && !e.altKey;
        }
        function toggleSelectedLogRow(row, keySet) {
            let key = '';
            try { key = decodeURIComponent(row.getAttribute('data-row-key') || ''); } catch (err) {}
            if (!key) return;
            if (keySet.has(key)) keySet.delete(key);
            else keySet.add(key);
            row.classList.toggle('selected', keySet.has(key));
            lastRowToggleAt = Date.now();
        }
        // On macOS Ctrl+click is also a right click: no context menu on a log row,
        // and toggle here when the webview sent no left mousedown for it.
        [['packageLogTableBody', 'tr.package-log-row', () => selectedPackageRowKeys],
         ['packageHistoryTableBody', 'tr.package-history-row', () => selectedPackageHistoryRowKeys]].forEach(([bodyId, rowSelector, keys]) => {
            document.getElementById(bodyId)?.addEventListener('contextmenu', (e) => {
                const row = e.target.closest(rowSelector);
                if (!row || !e.ctrlKey) return;
                e.preventDefault();
                if (Date.now() - lastRowToggleAt > 400) toggleSelectedLogRow(row, keys());
            });
        });

        // --- Row Selection for Package Log (click + drag) ---
        let isSelectingRows = false;
        let dragStartIndex = null;

        let packageSelectionAnchor = null;

        function updateSelectionRange(startIdx, endIdx) {
            // Indices address packageView, so a range can span rows that are
            // scrolled out of the DOM.
            if (packageView.length === 0) return;
            const minIdx = Math.max(0, Math.min(startIdx, endIdx));
            const maxIdx = Math.min(packageView.length - 1, Math.max(startIdx, endIdx));
            selectedPackageRowKeys.clear();
            for (let i = minIdx; i <= maxIdx; i++) selectedPackageRowKeys.add(getPackageRowKey(packageView[i]));
            document.querySelectorAll('#packageLogTableBody tr.package-log-row').forEach(r => {
                let key = '';
                try { key = decodeURIComponent(r.getAttribute('data-row-key') || ''); } catch (err) {}
                r.classList.toggle('selected', selectedPackageRowKeys.has(key));
            });
        }

        document.getElementById('packageLogTableBody').addEventListener('mousedown', (e) => {
            const row = e.target.closest('tr.package-log-row');
            if (!row) return;
            if (e.detail && e.detail >= 2) return;
            if (document.activeElement && (document.activeElement.tagName === 'INPUT' || document.activeElement.tagName === 'TEXTAREA')) {
                document.activeElement.blur();
            }
            // Drop a leftover browser text selection (e.g. from a double-click drag).
            window.getSelection()?.removeAllRanges();
            const idx = parseInt(row.getAttribute('data-row-index') || '0', 10);
            if (isRowToggleClick(e)) {
                toggleSelectedLogRow(row, selectedPackageRowKeys);
                packageSelectionAnchor = idx;
                e.preventDefault();
                return;
            }
            isSelectingRows = true;
            if (e.shiftKey && packageSelectionAnchor !== null) {
                dragStartIndex = packageSelectionAnchor;
                updateSelectionRange(packageSelectionAnchor, idx);
            } else {
                packageSelectionAnchor = idx;
                dragStartIndex = idx;
                updateSelectionRange(idx, idx);
            }
            e.preventDefault();
        });

        document.getElementById('packageLogTableBody').addEventListener('mouseover', (e) => {
            if (!isSelectingRows || dragStartIndex === null) return;
            if (e.buttons === 0) {
                // The button was released outside the window, so no mouseup
                // reached us: stop the drag instead of following the pointer.
                isSelectingRows = false;
                dragStartIndex = null;
                return;
            }
            const row = e.target.closest('tr.package-log-row');
            if (!row) return;
            const idx = parseInt(row.getAttribute('data-row-index') || '0', 10);
            updateSelectionRange(dragStartIndex, idx);
        });

        function updateHistorySelectionRange(startIdx, endIdx) {
            const rows = Array.from(document.querySelectorAll('#packageHistoryTableBody tr.package-history-row'));
            if (rows.length === 0) return;
            const [minIdx, maxIdx] = startIdx <= endIdx ? [startIdx, endIdx] : [endIdx, startIdx];
            selectedPackageHistoryRowKeys.clear();
            rows.forEach(r => {
                const idx = parseInt(r.getAttribute('data-row-index') || '-1', 10);
                if (idx >= minIdx && idx <= maxIdx) {
                    const rawKey = r.getAttribute('data-row-key') || '';
                    try { selectedPackageHistoryRowKeys.add(decodeURIComponent(rawKey)); } catch (err) {}
                    r.classList.add('selected');
                } else {
                    r.classList.remove('selected');
                }
            });
        }

        document.getElementById('packageHistoryTableBody').addEventListener('mousedown', (e) => {
            const row = e.target.closest('tr.package-history-row');
            if (!row) return;
            if (e.detail && e.detail >= 2) return;
            if (document.activeElement && (document.activeElement.tagName === 'INPUT' || document.activeElement.tagName === 'TEXTAREA')) {
                document.activeElement.blur();
            }
            window.getSelection()?.removeAllRanges();
            const idx = parseInt(row.getAttribute('data-row-index') || '0', 10);
            if (isRowToggleClick(e)) {
                toggleSelectedLogRow(row, selectedPackageHistoryRowKeys);
                historySelectionAnchor = idx;
                e.preventDefault();
                return;
            }
            isSelectingHistoryRows = true;
            if (e.shiftKey && historySelectionAnchor !== null) {
                historyDragStartIndex = historySelectionAnchor;
                updateHistorySelectionRange(historySelectionAnchor, idx);
            } else {
                historySelectionAnchor = idx;
                historyDragStartIndex = idx;
                updateHistorySelectionRange(idx, idx);
            }
            e.preventDefault();
        });

        document.getElementById('packageHistoryTableBody').addEventListener('mouseover', (e) => {
            if (!isSelectingHistoryRows || historyDragStartIndex === null) return;
            if (e.buttons === 0) {
                isSelectingHistoryRows = false;
                historyDragStartIndex = null;
                return;
            }
            const row = e.target.closest('tr.package-history-row');
            if (!row) return;
            const idx = parseInt(row.getAttribute('data-row-index') || '0', 10);
            updateHistorySelectionRange(historyDragStartIndex, idx);
        });

        document.getElementById('packageHistoryTableBody').addEventListener('dblclick', (e) => {
            const row = e.target.closest('tr.package-history-row');
            if (!row) return;
            isSelectingHistoryRows = false;
            historyDragStartIndex = null;
            const rawKey = row.getAttribute('data-row-key') || '';
            try { selectedPackageHistoryRowKeys.add(decodeURIComponent(rawKey)); } catch {}
            const selected = getSelectedPackageHistoryRows();
            openLogDetailModal(selected.length > 0 ? selected : [row]);
        });

        function endPackageRowDrags() {
            isSelectingRows = false;
            dragStartIndex = null;
            isSelectingHistoryRows = false;
            historyDragStartIndex = null;
        }
        document.addEventListener('mouseup', endPackageRowDrags);
        window.addEventListener('blur', endPackageRowDrags);

        // Only a click on empty space clears the selected rows (and any
        // browser text selection in the log).  Buttons, inputs and quick
        // filters keep the selection, so a row picked in a filtered view can
        // be followed into the full log.
        function clearPackageLiveSelection() {
            // Only the live table's drag: this runs on every mousedown outside it,
            // including the one that starts a drag in Recorded Log.
            isSelectingRows = false;
            dragStartIndex = null;
            packageSelectionAnchor = null;
            const sel = window.getSelection();
            const body = document.getElementById('packageLogTableBody');
            if (sel && sel.rangeCount && body && body.contains(sel.anchorNode)) sel.removeAllRanges();
            if (!selectedPackageRowKeys.size) return;
            selectedPackageRowKeys.clear();
            document.querySelectorAll('#packageLogTableBody tr.package-log-row.selected').forEach(r => r.classList.remove('selected'));
        }
        document.addEventListener('mousedown', (e) => {
            if (e.button !== 0) return;
            const target = e.target;
            if (target.closest('#logDetailModal, #packageQuickFilterEditor, #packageNewRowsBtn')) return;
            const container = document.getElementById('packageLogContainer');
            if (container && container.contains(target)) {
                if (target.closest('tr.package-log-row, thead')) return;
                // A click on the scrollbar lands outside the client area.
                const rect = container.getBoundingClientRect();
                if (e.clientX - rect.left >= container.clientWidth || e.clientY - rect.top >= container.clientHeight) return;
                clearPackageLiveSelection();
                return;
            }
            if (target.closest('button, input, select, textarea, label, a, [role="button"], .resizer')) return;
            clearPackageLiveSelection();
        });

        // --- Ctrl+A / Cmd+A inside a popup selects only that popup's text ---
        const POPUP_SELECT_ALL_TARGETS = {
            logDetailModal: '#logDetailContent',
            jsonModal: '#jsonContent',
            packageStreamModal: 'tbody',
            packageHistoryModal: '#packageHistoryTableBody',
            packageQuickFilterEditor: 'tbody',
            deviceNamesModal: 'tbody',
            perfSessionsModal: 'tbody',
        };
        // Esc closes only the popup on top, through its own close button. The Package
        // Log Stream screen is not here: it is where a capture runs, not an overlay.
        const POPUP_CLOSE_BUTTONS = {
            logDetailModal: 'closeLogDetailModal',
            jsonModal: 'closeJsonModal',
            packageHistoryModal: 'closePackageHistoryModal',
            packageQuickFilterEditor: 'closePackageQuickFilterEditor',
            perfSessionsModal: 'perfSessionsClose',
            deviceNamesModal: 'closeDeviceNamesModal',
        };
        function topmostOpenPopup() {
            let top = null;
            let topZ = -1;
            Object.keys(POPUP_SELECT_ALL_TARGETS).forEach(id => {
                const modal = document.getElementById(id);
                if (!modal || !modal.getClientRects().length) return;
                const z = Number(getComputedStyle(modal).zIndex) || 0;
                if (z >= topZ) { top = modal; topZ = z; }
            });
            return top;
        }
        function selectPopupText(modal) {
            const content = modal.querySelector(POPUP_SELECT_ALL_TARGETS[modal.id]);
            if (!content) return;
            const range = document.createRange();
            range.selectNodeContents(content);
            const selection = window.getSelection();
            selection.removeAllRanges();
            selection.addRange(range);
        }
        document.addEventListener('keydown', (e) => {
            if (!(e.ctrlKey || e.metaKey) || e.altKey || e.shiftKey || e.key.toLowerCase() !== 'a') return;
            const active = document.activeElement;
            const modal = topmostOpenPopup();
            if (!modal) return;
            const typing = active && (active.tagName === 'INPUT' || active.tagName === 'TEXTAREA' || active.isContentEditable);
            // A text box in the popup keeps its own select-all; one behind it does not.
            if (typing && modal.contains(active)) return;
            e.preventDefault();
            selectPopupText(modal);
        });
        document.addEventListener('keydown', (e) => {
            if (e.key !== 'Escape' || e.isComposing || e.repeat || e.defaultPrevented) return;
            if (perfHelp.anchor) return;  // Esc closes the open help tip first
            const closeId = POPUP_CLOSE_BUTTONS[topmostOpenPopup()?.id];
            if (!closeId) return;
            e.preventDefault();
            document.getElementById(closeId)?.click();
        });
        // The desktop window's own Select All (menu) does not go through keydown.
        document.addEventListener('selectionchange', () => {
            const selection = window.getSelection();
            if (!selection || selection.isCollapsed || !selection.rangeCount) return;
            const modal = topmostOpenPopup();
            if (!modal || modal.contains(selection.anchorNode)) return;
            const range = selection.getRangeAt(0);
            if (range.commonAncestorContainer !== modal && range.commonAncestorContainer.contains(modal)
                && range.intersectsNode(modal)) selectPopupText(modal);
        });

        // --- Ctrl+C to copy selected package log rows ---
        // The selected rows are copied straight away, no popup needed.  While the
        // Log Details popup is open, or any text is highlighted, the normal copy
        // runs instead, so copying part of the text copies only that part.
        document.addEventListener('keydown', async (e) => {
            if (!(e.ctrlKey || e.metaKey) || e.altKey || e.key.toLowerCase() !== 'c') return;
            const active = document.activeElement;
            if (active && (active.tagName === 'INPUT' || active.tagName === 'TEXTAREA' || active.isContentEditable)) return;
            if (logDetailModal && !logDetailModal.classList.contains('hidden')) return;
            const textSelection = window.getSelection();
            if (textSelection && !textSelection.isCollapsed && String(textSelection).trim()) return;
            const selectedRows = getActiveSelectedLogRows();
            if (selectedRows.length === 0) return;
            e.preventDefault();
            const lines = selectedRows.map(r => packageRowCellTexts(r).join('\\t'));
            if (!(await copyTextToClipboard(lines.join('\\n')))) console.error('Copy failed');
        });
        
        function renderSdkCheckPresetOptions() {
            const container = document.getElementById('sdkCheckPresetList');
            if (!container) return;
            const selectedPresetName = Array.from(container.querySelectorAll('input[name="sdkCheckPreset"]'))
                .find(input => input.checked)?.value || '';
            const presets = Object.entries(sdkCheckPresets || {})
                .filter(([, preset]) => preset && (preset.platform === 'all' || preset.platform === activePlatform));
            if (presets.length === 0) {
                container.innerHTML = '<span class="text-xs text-slate-500">Chưa có preset.</span>';
                return;
            }
            container.innerHTML = presets.map(([name, preset]) => `
                <label class="inline-flex items-center gap-2 rounded-md border border-indigo-200 bg-white px-3 py-2 text-sm font-semibold text-slate-800 shadow-sm cursor-pointer hover:bg-indigo-50">
                    <input type="radio" name="sdkCheckPreset" value="${escapeAttribute(name)}" class="h-4 w-4 text-indigo-600 border-gray-300 focus:ring-indigo-500"${sdkCheckClearPending ? ' disabled' : ''}>
                    <span>${escapeHTML(name)}</span>
                    <span class="text-[11px] font-normal text-slate-500">${Array.isArray(preset.lines) ? preset.lines.length - 1 : 0} SDKs</span>
                </label>
            `).join('');
            if (selectedPresetName) {
                container.querySelectorAll('input[name="sdkCheckPreset"]').forEach(input => {
                    input.checked = input.value === selectedPresetName;
                });
            }
        }

        let sdkCheckPresetsLoadPromise = null;
        async function loadSdkCheckPresetsFromGit(force = false) {
            if (force) sdkCheckPresetsLoadPromise = null;
            if (sdkCheckPresetsLoadPromise) return sdkCheckPresetsLoadPromise;
            const status = document.getElementById('sdkCheckPresetStatus');
            if (status) status.textContent = 'Đang tải danh sách từ GitHub...';
            sdkCheckPresetsLoadPromise = (async () => {
                try {
                    const refreshQuery = force ? '&refresh=1' : '';
                    const response = await fetch(`/api/sdk-check-presets?ts=${Date.now()}${refreshQuery}`, {cache: 'no-store'});
                    const payload = await response.json();
                    if (!response.ok || !payload.ok || !payload.presets) throw new Error(payload.error || 'preset_load_failed');
                    sdkCheckPresets = payload.presets;
                    renderSdkCheckPresetOptions();
                    renderBrightSkadPresetOptions();
                    const sourceText = payload.source === 'github' ? 'GitHub' : 'Local fallback';
                    if (status) status.textContent = `${sourceText}: chọn preset để tự nạp danh sách.`;
                } catch (error) {
                    renderSdkCheckPresetOptions();
                    renderBrightSkadPresetOptions();
                    if (status) status.textContent = 'Không tải được GitHub, đang dùng danh sách local.';
                    console.warn('SDK preset load failed', error);
                } finally {
                    sdkCheckPresetsLoadPromise = null;
                }
            })();
            return sdkCheckPresetsLoadPromise;
        }

        function applySdkCheckPreset(name) {
            if (sdkCheckClearPending) return;
            const preset = sdkCheckPresets?.[name];
            if (!preset || (preset.platform !== 'all' && preset.platform !== activePlatform)) return;
            const lines = Array.isArray(preset?.lines) ? preset.lines.filter(line => String(line).trim()) : [];
            const input = document.getElementById('sdkCheckInput');
            if (!input || !lines.length) return;
            input.value = lines.join('\\n');
            // start_sdk_check atomically replaces the previous preset/state. Do
            // not send stop first: concurrent Socket.IO handlers could leave
            // the newly selected check inactive and make the table appear stuck.
            socket.emit('start_sdk_check', {text: input.value});
            sdkCheckRunning = true;
            const btn = document.getElementById('startSdkCheckBtn');
            if (btn) btn.textContent = 'Stop Checking';
            const status = document.getElementById('sdkCheckPresetStatus');
            if (status) status.textContent = `${name} loaded and checking (${lines.length - 1} SDKs).`;
        }

        renderSdkCheckPresetOptions();
        renderBrightSkadPresetOptions();
        document.getElementById('sdkCheckPresetList')?.addEventListener('change', (event) => {
            const input = event.target.closest('input[name="sdkCheckPreset"]');
            if (input?.checked) applySdkCheckPreset(input.value);
        });

        socket.on('clear_all_logs_complete', () => {
            sdkCheckClearPending = false;
            renderSdkCheckPresetOptions();
            lastPackageLogs = [];
            selectedPackageRowKeys.clear();
            pausedPackageSnapshot = [];
            renderPackageLogTable(true);
            const status = document.getElementById('sdkCheckPresetStatus');
            if (status && !sdkCheckRunning) status.textContent = 'Chọn preset để tự nạp danh sách.';
        });

        document.getElementById('sdkCheckInput')?.addEventListener('input', () => {
            document.querySelectorAll('input[name="sdkCheckPreset"]').forEach(input => input.checked = false);
            const status = document.getElementById('sdkCheckPresetStatus');
            if (status) status.textContent = 'Manual input đang được sử dụng.';
        });

        document.getElementById('reloadSdkCheckPresetsBtn')?.addEventListener('click', () => {
            loadSdkCheckPresetsFromGit(true);
        });

        document.getElementById('reloadBrightSkadPresetsBtn')?.addEventListener('click', async (event) => {
            const button = event.currentTarget;
            if (!button) return;
            const originalText = button.textContent || 'Reload';
            button.disabled = true;
            button.textContent = 'Reloading...';
            try {
                await loadSdkCheckPresetsFromGit(true);
            } finally {
                button.disabled = false;
                button.textContent = originalText;
            }
        });

        // Refresh remote presets on every app/page start so an edited GitHub list is available immediately.
        loadSdkCheckPresetsFromGit();

        document.getElementById('startSdkCheckBtn').addEventListener('click', () => {
             const btn = document.getElementById('startSdkCheckBtn');
             if (sdkCheckRunning) {
                 socket.emit('stop_sdk_check');
                 sdkCheckRunning = false;
                 btn.textContent = 'Start Checking';
                 return;
             }
             const text = document.getElementById('sdkCheckInput').value;
             if(text) {
                 socket.emit('start_sdk_check', {text: text});
                 sdkCheckRunning = true;
                 btn.textContent = 'Stop Checking';
             }
        });
        
        function setPackageControlsEnabled(enabled) {
            const packageIdInput = document.getElementById('packageIdInput');
            const packageCheckboxes = document.querySelectorAll('.package-id-checkbox');
            if (packageIdInput) packageIdInput.disabled = !enabled;
            packageCheckboxes.forEach(cb => cb.disabled = !enabled);
        }

        const packageStreamModal = document.getElementById('packageStreamModal');
        const startPackageLogBtn = document.getElementById('startPackageLogBtn');
        const pausePackageLogBtn = document.getElementById('pausePackageLogBtn');
        const stopPackageLogBtn = document.getElementById('stopPackageLogBtn');

        function setPackageRunningState(isRunning) {
            if (!startPackageLogBtn) return;
            startPackageLogBtn.textContent = isRunning ? 'Running...' : 'Start';
            startPackageLogBtn.disabled = isRunning;
            startPackageLogBtn.classList.toggle('opacity-60', isRunning);
            startPackageLogBtn.classList.toggle('cursor-not-allowed', isRunning);
            setPackageControlsEnabled(!isRunning);
        }

        function openPackageStreamModal() {
            packageStreamModal?.classList.remove('hidden');
            document.getElementById('iosFullLogLaunchBtn')?.classList.toggle('hidden', activePlatform !== 'ios');
        }

        // iOS: reopen a Development build so its logs are not <private>.
        const IOS_FULL_LOG_ERRORS = {
            ios_tool_missing: 'Chưa có pymobiledevice3 (cài như ở tab Performance).',
            no_ios_device: 'Chưa có iPhone cắm USB.',
            choose_device: 'Đang cắm nhiều iPhone: chọn máy ở Filter by Device trước.',
            device_not_connected: 'Máy đang chọn không còn kết nối USB.',
            search_required: 'Chưa có Bundle Search của game.',
            app_not_found: 'Không tìm thấy game này trên iPhone.',
            app_ambiguous: 'Có nhiều app khớp tên này, gõ Bundle Search cụ thể hơn.',
            not_development_build: 'Game này không phải bản Development (TestFlight/App Store luôn bị che <private>).',
            launch_failed: 'Không mở được game. iOS 16 trở lên cần bật Developer Mode trên iPhone (Cài đặt › Quyền riêng tư & Bảo mật).',
            launch_failed_old_ios: 'Không mở được game. Mở khoá màn hình iPhone rồi thử lại.',
            developer_mode_off: 'iPhone chưa bật Developer Mode: vào Cài đặt › Quyền riêng tư & Bảo mật › Developer Mode, bật lên rồi thử lại.',
            ios_17_early_needs_mac: 'iPhone chạy iOS 17.0 đến 17.3 chỉ dùng được với máy Mac. Trên Windows hãy cập nhật iPhone lên iOS 17.4 trở lên.',
            ddi_failed: 'Chưa mount được Developer Disk Image (iOS dưới 17 cần gói này để mở game). Mở khoá màn hình iPhone, kiểm tra mạng của máy tính rồi thử lại.',
            timeout: 'Mở game quá lâu, thử lại.',
        };
        function launchIosFullLogs(btn) {
            if (!btn || btn.disabled) return;
            const label = btn.textContent;
            btn.disabled = true;
            btn.textContent = 'Đang mở game...';
            fetch('/api/ios/launch-full-logs', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({
                    search: packageStreamTarget || '',
                    device_id: (typeof selectedDevice !== 'undefined' && selectedDevice !== 'all') ? selectedDevice : '',
                }),
            })
                .then(r => r.json())
                .then(data => {
                    if (data.ok) {
                        btn.textContent = `Đã mở ${data.name || data.bundle_id} (xem đủ log)`;
                        setTimeout(() => { btn.textContent = label; }, 4000);
                        return;
                    }
                    btn.textContent = label;
                    const message = IOS_FULL_LOG_ERRORS[data.error] || `Không mở được game: ${data.error || 'unknown'}`;
                    alert(data.detail ? `${message}\n\n${data.detail}` : message);
                })
                .catch(err => { btn.textContent = label; alert(`Không mở được game: ${err}`); })
                .finally(() => { btn.disabled = false; });
        }
        document.getElementById('iosFullLogLaunchBtn')?.addEventListener('click', (event) => launchIosFullLogs(event.currentTarget));

        function closePackageStreamModal() {
            packageStreamModal?.classList.add('hidden');
        }

        // Project switcher inside the Stream window.  Switching works like
        // Stop + Start outside: the server closes and keeps the current
        // session in history, then starts a new session for the new project.
        var packageStreamTarget = '';
        function renderPackageStreamProjects() {
            const select = document.getElementById('packageStreamProjectSelect');
            if (!select) return;
            const platform = activePlatform === 'ios' ? 'ios' : 'android';
            const items = (typeof packageLogPresets !== 'undefined' ? packageLogPresets : [])
                .filter(project => project && project[platform]?.id)
                .map(project => ({ id: project[platform].id, label: project[platform].label || project[platform].id }));
            if (packageStreamTarget && !items.some(item => item.id === packageStreamTarget)) {
                items.unshift({ id: packageStreamTarget, label: `${packageStreamTarget} (custom)` });
            }
            select.innerHTML = items.length
                ? items.map(item => `<option value="${qfEsc(item.id)}">${qfEsc(item.label)}</option>`).join('')
                : '<option value="">No projects</option>';
            select.value = packageStreamTarget || '';
        }
        function switchPackageStreamProject(pkg) {
            pkg = String(pkg || '').trim();
            if (!pkg || pkg === packageStreamTarget) return;
            setPackagePauseState(false);
            resetPackageLogUiState();
            const input = document.getElementById('packageIdInput');
            if (input) input.value = pkg;
            document.querySelectorAll('.package-id-checkbox').forEach(cb => { cb.checked = cb.value === pkg; });
            packageStreamTarget = pkg;
            socket.emit('start_package_log', {package_id: pkg});
            setPackageRunningState(true);
            renderPackageStreamProjects();
        }
        document.getElementById('packageStreamProjectSelect')?.addEventListener('change', (e) => {
            switchPackageStreamProject(e.target.value);
        });

        function resetPackageLogUiState() {
            const packageIdInput = document.getElementById('packageIdInput');
            const tagInput = document.getElementById('packageTagFilterInput');
            const filter1 = document.getElementById('packageFilterInput');
            const filter2 = document.getElementById('packageFilterInput2');
            const filter3 = document.getElementById('packageFilterInput3');
            const showErrorsOnly = document.getElementById('showErrorsOnly');
            const showWarningsOnly = document.getElementById('showWarningsOnly');
            const autoScroll = document.getElementById('autoScroll');
            const allQuickTag = document.querySelector('input[name="tagQuickFilter"][value=""]');
            const packageContainer = document.getElementById('packageLogContainer');

            if (packageIdInput) packageIdInput.value = '';
            document.querySelectorAll('.package-id-checkbox').forEach(cb => { cb.checked = false; });
            if (tagInput) tagInput.value = '';
            if (filter1) filter1.value = '';
            if (filter2) filter2.value = '';
            if (filter3) filter3.value = '';
            if (showErrorsOnly) showErrorsOnly.checked = false;
            if (showWarningsOnly) showWarningsOnly.checked = false;
            if (autoScroll) autoScroll.checked = true;
            if (allQuickTag) allQuickTag.checked = true;
            packageSelectedRowIndex = null;
            packageDragAnchor = null;
            packageLastClickedIndex = null;
            packageUiPaused = false;
            pausedPackageSnapshot = [];
            packageStickToBottom = true;
            packageNewRowsWhileAway = 0;
            updatePackageNewRowsButton();
            updatePackagePauseLabel();
            if (packageContainer) packageContainer.scrollTop = 0;
            renderPackageLogTable(true);
        }

        function updatePackagePauseLabel() {
            if (!pausePackageLogBtn) return;
            if (!packageUiPaused) {
                pausePackageLogBtn.textContent = 'Pause';
            } else {
                pausePackageLogBtn.textContent = packagePausedNewRows > 0
                    ? `Resume (+${packagePausedNewRows.toLocaleString()})`
                    : 'Resume';
            }
        }

        function setPackagePauseState(isPaused) {
            // Pause freezes the view only.  Rows keep arriving in the store,
            // so Resume shows everything received in the meantime.
            packageUiPaused = isPaused;
            packagePausedAtSeq = lastPackageSeq;
            packagePausedNewRows = 0;
            pausedPackageSnapshot = [];
            if (pausePackageLogBtn) {
                pausePackageLogBtn.classList.toggle('bg-amber-500', !isPaused);
                pausePackageLogBtn.classList.toggle('hover:bg-amber-600', !isPaused);
                pausePackageLogBtn.classList.toggle('bg-emerald-500', isPaused);
                pausePackageLogBtn.classList.toggle('hover:bg-emerald-600', isPaused);
            }
            updatePackagePauseLabel();
            renderPackageLogTable(true);
        }

        function startPackageLogFromInput() {
             const packageInput = document.getElementById('packageIdInput');
             const pkg = String(packageInput?.value || '').trim();
             if (!pkg) {
                 alert(activePlatform === 'ios'
                     ? 'Chọn hoặc nhập Bundle Search trước khi start Package Log.'
                     : 'Chọn hoặc nhập Package ID trước khi start Package Log.');
                 packageInput?.focus();
                 return '';
             }
             setPackagePauseState(false);
             packageStreamTarget = pkg;
             renderPackageStreamProjects();
             openPackageStreamModal();
             socket.emit('start_package_log', {package_id: pkg});
             setPackageRunningState(true);
             return pkg;
        }
        startPackageLogBtn?.addEventListener('click', () => { startPackageLogFromInput(); });
        // Clear data: Android `pm clear`; iOS empties a Development build's data container.
        const CLEAR_DATA_ERRORS = {
            no_device: 'Chưa có máy cắm USB.',
            choose_device: 'Đang cắm nhiều máy: chọn máy ở Filter by Device trước.',
            device_not_connected: 'Máy đang chọn không còn kết nối.',
            search_required: 'Chọn hoặc nhập game trước.',
            invalid_package: 'Package ID không hợp lệ (vd: com.indiez.nonogram).',
            ios_tool_missing: 'Chưa có pymobiledevice3 (cài như ở tab Performance).',
            app_not_found: 'Không tìm thấy game này trên iPhone.',
            app_ambiguous: 'Có nhiều app khớp tên này, gõ cụ thể hơn.',
            not_development_build: 'Chỉ xóa được dữ liệu bản Development trên iOS (TestFlight/App Store thì phải xóa app).',
            clear_failed: 'Không xóa được dữ liệu.',
            clear_incomplete: 'Đã xóa nhưng còn sót một phần dữ liệu.',
            timeout: 'Xóa quá lâu, thử lại.',
        };
        document.getElementById('clearAppDataBtn')?.addEventListener('click', (event) => {
            const btn = event.currentTarget;
            if (btn.disabled) return;
            const pkg = String(document.getElementById('packageIdInput')?.value || '').trim();
            if (!pkg) { alert(CLEAR_DATA_ERRORS.search_required); return; }
            const deviceId = (typeof selectedDevice !== 'undefined' && selectedDevice !== 'all') ? selectedDevice : '';
            const target = deviceId ? ` trên máy ${deviceId}` : '';
            const note = activePlatform === 'ios' ? '\\n(iOS: game sẽ bị tắt; Keychain giữ nguyên như khi xóa app.)' : '';
            if (!confirm(`Xóa TOÀN BỘ dữ liệu của "${pkg}"${target}?\nKhông hoàn tác được.${note}`)) return;
            const label = btn.textContent;
            btn.disabled = true;
            btn.textContent = 'Đang xóa...';
            const send = (assumeStopped) => fetch('/api/clear-app-data', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ search: pkg, device_id: deviceId, assume_stopped: assumeStopped }),
            }).then(r => r.json());
            send(false)
                .then(data => {
                    // The developer tools cannot reach this iPhone: the game cannot be closed from here.
                    if (data.error === 'stop_unavailable' && confirm(`Không tự tắt được ${data.name || pkg} trên iPhone này .\nVuốt tắt game trên máy, rồi bấm OK để xóa dữ liệu.`)) {
                        return send(true);
                    }
                    return data;
                })
                .then(data => {
                    if (data.error === 'stop_unavailable') return;
                    if (data.ok) {
                        alert(`Đã xóa dữ liệu ${data.name || pkg}. Mở game lại sẽ như mới cài.`);
                        return;
                    }
                    const message = CLEAR_DATA_ERRORS[data.error] || `Không xóa được: ${data.error || 'unknown'}`;
                    const extra = data.left && data.left.length ? `\n\nCòn lại: ${data.left.join(', ')}` : (data.detail ? `\n\n${data.detail}` : '');
                    alert(message + extra);
                })
                .catch(err => alert(`Không xóa được: ${err}`))
                .finally(() => { btn.disabled = false; btn.textContent = label; });
        });

        // iOS 26+: start capturing first, then reopen the game so it logs from its
        // first line without <private> (status shows on the button in the Stream window).
        document.getElementById('startPackageLogIosFullBtn')?.addEventListener('click', () => {
            if (activePlatform !== 'ios') return;
            if (startPackageLogFromInput()) launchIosFullLogs(document.getElementById('iosFullLogLaunchBtn'));
        });

        pausePackageLogBtn?.addEventListener('click', () => {
            setPackagePauseState(!packageUiPaused);
        });

        stopPackageLogBtn?.addEventListener('click', () => {
            packageStreamTarget = '';
            socket.emit('start_package_log', {package_id: ''});
            setPackagePauseState(false);
            closePackageStreamModal();
            setPackageRunningState(false);
            resetPackageLogUiState();
        });

        // Clear the screen only: rows received so far are hidden, new rows keep
        // showing.  Recording, the session and Recorded Logs keep every row.
        document.getElementById('clearPackageViewBtn')?.addEventListener('click', () => {
            packageClearedAtSeq = lastPackageSeq;
            lastPackageLogs = [];
            packageHistoryPrefix = [];
            packageOlderExhausted = false;
            setPackageOlderStatus('');
            if (packageUiPaused) {
                packagePausedAtSeq = lastPackageSeq;
                packagePausedNewRows = 0;
                updatePackagePauseLabel();
            }
            selectedPackageRowKeys.clear();
            packageSelectionAnchor = null;
            packageStickToBottom = true;
            packageNewRowsWhileAway = 0;
            updatePackageNewRowsButton();
            const container = document.getElementById('packageLogContainer');
            if (container) container.scrollTop = 0;
            renderPackageLogTable(true);
        });

        // --- Column Resizer (Package Log Table) ---
        (function setupColumnResizers() {
            let active = null;
            let startX = 0;
            let startWidth = 0;

            function onMouseMove(e) {
                if (!active) return;
                const dx = e.clientX - startX;
                const newWidth = Math.max(50, startWidth + dx);
                const colClass = active.getAttribute('data-col');
                const colEl = document.querySelector(`.col-${colClass}`);
                if (colEl) colEl.style.width = newWidth + 'px';
            }

            function onMouseUp() {
                if (!active) return;
                document.removeEventListener('mousemove', onMouseMove);
                document.removeEventListener('mouseup', onMouseUp);
                document.body.style.cursor = '';
                document.body.style.userSelect = '';
                active = null;
            }

            document.addEventListener('mousedown', (e) => {
                const resizer = e.target.closest('.resizer');
                if (!resizer) return;
                if (!(isPausedClient || pauseBtn.textContent === 'Resume')) return;
                e.preventDefault();
                active = resizer;
                const colClass = resizer.getAttribute('data-col');
                const headerCell = document.querySelector(`th.${colClass}`);
                startX = e.clientX;
                startWidth = headerCell ? headerCell.offsetWidth : 0;
                    document.body.style.cursor = 'col-resize';
                    document.body.style.userSelect = 'none';
                    document.addEventListener('mousemove', onMouseMove);
                    document.addEventListener('mouseup', onMouseUp);
            });
            // Apply initial state
            setResizerEnabled(isPausedClient);
        })();

        // --- Package Log Quick Select ---
        const packageIdInput = document.getElementById('packageIdInput');
        const packageQuickSelectList = document.getElementById('packageQuickSelectList');
        const packageQuickSelectStatus = document.getElementById('packageQuickSelectStatus');
        const reloadPackagePresetsBtn = document.getElementById('reloadPackagePresetsBtn');
        let packageLogPresets = [];
        let packageLogPresetsRequestId = 0;

        function renderPackageLogPresets() {
            if (!packageQuickSelectList) return;
            const currentValue = String(packageIdInput?.value || '').trim();
            packageQuickSelectList.replaceChildren();
            const platform = activePlatform === 'ios' ? 'ios' : 'android';
            const visiblePresets = packageLogPresets.filter(item => item && item[platform]?.id);
            if (!visiblePresets.length) {
                const empty = document.createElement('span');
                empty.className = 'text-slate-500 italic';
                empty.textContent = 'No projects configured for this platform.';
                packageQuickSelectList.appendChild(empty);
                return;
            }

            visiblePresets.forEach((project) => {
                const target = project[platform];
                const label = document.createElement('label');
                label.className = 'inline-flex items-center gap-2';

                const checkbox = document.createElement('input');
                checkbox.type = 'checkbox';
                checkbox.className = 'package-id-checkbox h-4 w-4 text-indigo-600 border-gray-300 rounded focus:ring-indigo-500';
                checkbox.value = target.id;
                checkbox.checked = currentValue === target.id;
                checkbox.dataset.androidValue = project.android?.id || '';
                checkbox.dataset.androidLabel = project.android?.label || '';
                checkbox.dataset.iosValue = project.ios?.id || '';
                checkbox.dataset.iosLabel = project.ios?.label || '';
                checkbox.dataset.projectCode = project.code || '';
                label.appendChild(checkbox);

                const text = document.createElement('span');
                text.textContent = target.label || target.id;
                label.appendChild(text);
                packageQuickSelectList.appendChild(label);
            });
            syncPlatformUi();
            renderPackageStreamProjects();
            const running = startPackageLogBtn && startPackageLogBtn.textContent !== 'Start';
            setPackageControlsEnabled(!running);
        }

        async function loadPackageLogPresets(forceRemote = false) {
            const requestId = ++packageLogPresetsRequestId;
            if (packageQuickSelectStatus) packageQuickSelectStatus.textContent = 'Loading projects...';
            if (reloadPackagePresetsBtn) reloadPackagePresetsBtn.disabled = true;
            try {
                const refreshQuery = forceRemote ? '&refresh=1' : '';
                const response = await fetch(`/api/package-log-presets?ts=${Date.now()}${refreshQuery}`, {cache: 'no-store'});
                const payload = await response.json();
                if (requestId !== packageLogPresetsRequestId) return;
                if (!response.ok || !payload.ok || !Array.isArray(payload.presets)) {
                    throw new Error(payload.error || 'package_log_presets_unavailable');
                }
                packageLogPresets = payload.presets;
                renderPackageLogPresets();
                const sourceText = payload.source === 'github' ? 'GitHub' : 'Local file';
                if (packageQuickSelectStatus) {
                    packageQuickSelectStatus.textContent = `${sourceText}: ${packageLogPresets.length} projects`;
                }
            } catch (error) {
                if (requestId !== packageLogPresetsRequestId) return;
                renderPackageLogPresets();
                if (packageQuickSelectStatus) packageQuickSelectStatus.textContent = 'Could not load project list.';
                console.warn('Package Log preset load failed', error);
            } finally {
                if (requestId === packageLogPresetsRequestId && reloadPackagePresetsBtn) {
                    reloadPackagePresetsBtn.disabled = false;
                }
            }
        }

        packageQuickSelectList?.addEventListener('change', (event) => {
            const selected = event.target.closest('input.package-id-checkbox');
            if (!selected) return;
            const checkboxes = packageQuickSelectList.querySelectorAll('.package-id-checkbox');
            if (selected.checked) {
                checkboxes.forEach(other => { if (other !== selected) other.checked = false; });
                packageIdInput.value = selected.value;
            } else if (packageIdInput.value === selected.value) {
                packageIdInput.value = '';
            }
        });

        // Manual input clears quick select.
        packageIdInput?.addEventListener('input', () => {
            packageQuickSelectList?.querySelectorAll('.package-id-checkbox').forEach(cb => { cb.checked = false; });
        });

        // Load the local file immediately so Package Log never waits on the
        // network.  Reload list explicitly checks the GitHub catalog for new
        // projects and falls back to the same local file when offline.
        reloadPackagePresetsBtn?.addEventListener('click', () => loadPackageLogPresets(true));
        loadPackageLogPresets(false);

        // Clear All should also stop package log and re-enable inputs
        clearAllBtn.addEventListener('click', () => {
            const btn = document.getElementById('startPackageLogBtn');
            if (btn && btn.textContent !== 'Start') {
                socket.emit('start_package_log', {package_id: ''});
                setPackagePauseState(false);
                closePackageStreamModal();
                setPackageRunningState(false);
                resetPackageLogUiState();
            }
            resetBrightSdkUiState();
            setPackageControlsEnabled(true);
        });

        loadPackageHistorySessions();
        
        // --- PERFORMANCE TAB (Android): FPS + memory sampled by the server over adb ---
        // Android: PSS breakdown from dumpsys meminfo + RSS. iOS: footprint (what iOS counts
        // against the app's memory limit, Xcode's "Memory") + resident size.
        const PERF_MEM_SERIES_BY_PLATFORM = {
            android: [
                { key: 'total_pss', label: 'Total PSS', color: '#2a78d6' },
                { key: 'graphics', label: 'Graphics', color: '#eb6834' },
                { key: 'native', label: 'Native', color: '#1baf7a' },
                { key: 'java', label: 'Java', color: '#eda100' },
                { key: 'rss', label: 'RSS', color: '#e87ba4' },
            ],
            ios: [
                { key: 'footprint', label: 'Footprint', color: '#2a78d6' },
                { key: 'resident', label: 'Resident', color: '#eb6834' },
            ],
        };
        const PERF_MEM_MAIN = {
            android: { key: 'total_pss', name: 'PSS', note: '· RSS every 1 s, PSS detail every 10 s' },
            ios: { key: 'footprint', name: 'Footprint', note: '· Footprint and Resident every 1 s' },
        };
        const perfMemSeries = () => PERF_MEM_SERIES_BY_PLATFORM[perf.platform] || PERF_MEM_SERIES_BY_PLATFORM.android;
        const perfMemMain = () => PERF_MEM_MAIN[perf.platform] || PERF_MEM_MAIN.android;
        const PERF_FPS_SERIES = [{ key: 'fps', label: 'FPS', color: '#2a78d6' }];
        const PERF_ERROR_TEXT = {
            app_not_running: 'The app is not running on the device. Switched game? Pick it (Use open app / Quick select) and press Restart.',
            layer_not_found: 'Cannot find the game screen yet. Open the game on the device.',
            game_not_drawing: 'The game is not drawing (0 FPS): an ad or another screen is on top, the app is in the background, or it is paused. Switched game? Pick it and press Restart.',
            ios_connecting: 'Connecting to the iPhone…',
            ios_disconnected: 'Lost the connection to the iPhone. Check the USB cable, then Start again.',
            ios_tool_missing: 'iOS needs pymobiledevice3 on this computer: run "pip3 install pymobiledevice3", then Start again.',
            app_not_on_screen: 'The selected game is not on screen (another app is open): FPS is paused, memory is still recorded.',
            app_not_installed: 'This bundle is not installed on the iPhone. Check the bundle name (same as Package Logcat), e.g. PixelArt.',
        };

        function perfErrorText(error) {
            if (PERF_ERROR_TEXT[error]) return PERF_ERROR_TEXT[error];
            const text = String(error || '');
            if (/ios_17_early_needs_mac/.test(text)) return 'iOS 17.0 to 17.3 can only be measured from a Mac. On Windows, update the iPhone to iOS 17.4 or later.';
            if (/native_tunnel/.test(text)) return 'This iPhone (iOS 17.0 to 17.3) needs a newer pymobiledevice3: run "pip3 install -U pymobiledevice3", then Start again.';
            if (/DeveloperMode/i.test(text)) return 'Turn on Developer Mode on the iPhone (Settings › Privacy & Security › Developer Mode), then Start again.';
            if (/PasswordProtected|NotPaired|PairingDialog|Trust/i.test(text)) return 'Unlock the iPhone and tap Trust, then Start again.';
            if (/DeviceNotFound|NoDeviceConnected/.test(text)) return PERF_ERROR_TEXT.ios_disconnected;
            if (/ddi_failed/.test(text)) return "Could not mount Apple's Developer Disk Image (needed below iOS 17). Unlock the iPhone, check this computer's internet connection, then Start again.";
            if (/ios_tool_missing/.test(text)) return PERF_ERROR_TEXT.ios_tool_missing;
            return text;
        }

        // Quick select reuses the Package Logcat project list (Package Log presets, read-only here).
        function perfRenderPresets() {
            const select = document.getElementById('perfPresetSelect');
            const platform = perf.platform === 'ios' ? 'ios' : 'android';
            const items = (typeof packageLogPresets !== 'undefined' ? packageLogPresets : []).filter(p => p && p[platform]?.id);
            const key = `${platform}:${items.map(p => p[platform].id).join('|')}`;
            if (select.dataset.key === key) return;
            select.dataset.key = key;
            select.innerHTML = `<option value="">${items.length ? 'Quick select…' : 'No projects'}</option>` + items
                .map(p => `<option value="${escapeHTML(p[platform].id)}">${escapeHTML(p[platform].label || p[platform].id)}</option>`).join('');
        }

        function perfRenderMemLegend() {
            const legend = document.getElementById('perfMemLegend');
            perfRenderPresets();
            if (legend.dataset.platform === perf.platform) return;
            legend.dataset.platform = perf.platform;
            legend.innerHTML = perfMemSeries()
                .map(s => `<span class="flex items-center gap-1" data-perf-help="mem_${s.key}"><span class="inline-block w-3 h-[3px] rounded" style="background:${s.color}"></span>${s.label}</span>`).join('');
            const main = perfMemMain();
            const ios = perf.platform === 'ios';
            perfRenderIosTool();
            // iOS targets the bundle name, like Package Logcat (e.g. PixelArt); Android the package.
            document.getElementById('perfPackageLabel').firstChild.nodeValue = ios ? 'Bundle:' : 'Package:';
            document.getElementById('perfPackageInput').placeholder = ios ? 'PixelArt' : 'com.example.game';
            perfRenderPresets();
            document.getElementById('perfMemNowLabel').textContent = `Memory now (${main.name})`;
            document.getElementById('perfMemPeakLabel').textContent = `Peak memory (${main.name})`;
            document.getElementById('perfMemNote').textContent = main.note;
            perfInitHelp();
        }
        const perf = { session: 0, total: 0, running: false, sessionPackage: '', sessionDevice: '', viewing: null, platform: 'android', samples: [], memSamples: [], captures: [], captureThreshold: 0, timer: null, hover: {} };

        function perfFormatTime(seconds) {
            const s = Math.max(0, Math.round(seconds));
            const h = Math.floor(s / 3600), m = Math.floor((s % 3600) / 60), r = s % 60;
            const mm = String(m).padStart(h ? 2 : 1, '0'), ss = String(r).padStart(2, '0');
            return h ? `${h}:${mm}:${ss}` : `${mm}:${ss}`;
        }

        function perfNiceMax(value, floor) {
            const v = Math.max(value, floor);
            const step = Math.pow(10, Math.floor(Math.log10(v)));
            for (const m of [1, 1.2, 1.5, 2, 2.5, 3, 4, 5, 6, 8, 10]) {
                if (m * step >= v) return m * step;
            }
            return 10 * step;
        }

        function perfDrawChart(canvas, points, series, opts) {
            const dpr = window.devicePixelRatio || 1;
            const width = canvas.clientWidth, height = canvas.clientHeight;
            if (!width || !height) return;
            if (canvas.width !== Math.round(width * dpr) || canvas.height !== Math.round(height * dpr)) {
                canvas.width = Math.round(width * dpr);
                canvas.height = Math.round(height * dpr);
            }
            const ctx = canvas.getContext('2d');
            ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
            ctx.clearRect(0, 0, width, height);
            ctx.font = '11px ui-sans-serif, system-ui, sans-serif';
            let maxY = 0;
            points.forEach(p => series.forEach(s => { const v = p[s.key]; if (v > maxY) maxY = v; }));
            // Direct labels read "<series> <value>": size the right margin to the widest one.
            const labelW = opts.directLabels ? Math.max(...series.map(s => ctx.measureText(`${s.label} ${Math.round(maxY)}`).width)) : 0;
            const pad = { left: 44, right: opts.directLabels ? Math.max(84, Math.ceil(labelW) + 26) : 16, top: 10, bottom: 24 };
            const plotW = width - pad.left - pad.right, plotH = height - pad.top - pad.bottom;
            const yMax = perfNiceMax(maxY, opts.minYMax || 1);
            const tMax = Math.max(points.length ? points[points.length - 1].t : 0, 60);
            const x = t => pad.left + (t / tMax) * plotW;
            const y = v => pad.top + plotH - (v / yMax) * plotH;
            // Axis/grid ink follows the theme (--perf-chart-* in the stylesheet).
            const ink = getComputedStyle(document.documentElement);
            const inkOf = (name, fallback) => ink.getPropertyValue(name).trim() || fallback;
            const axisInk = inkOf('--perf-chart-axis', '#cbd5e1'), gridInk = inkOf('--perf-chart-grid', '#eef0f3');
            const mutedInk = inkOf('--perf-chart-muted', '#6b7280'), labelInk = inkOf('--perf-chart-label', '#374151');
            const surfaceInk = inkOf('--perf-chart-surface', '#ffffff');
            ctx.font = '11px ui-sans-serif, system-ui, sans-serif';
            ctx.lineWidth = 1;
            for (let i = 0; i <= 4; i++) {
                const v = (yMax / 4) * i, yy = Math.round(y(v)) + 0.5;
                ctx.strokeStyle = i === 0 ? axisInk : gridInk;
                ctx.beginPath(); ctx.moveTo(pad.left, yy); ctx.lineTo(pad.left + plotW, yy); ctx.stroke();
                ctx.fillStyle = mutedInk; ctx.textAlign = 'right'; ctx.textBaseline = 'middle';
                ctx.fillText(String(Math.round(v)), pad.left - 6, yy);
            }
            ctx.textAlign = 'center'; ctx.textBaseline = 'top';
            const tickStep = [10, 15, 30, 60, 120, 300, 600, 900, 1800, 3600].find(s => tMax / s <= 8) || 7200;
            for (let t = 0; t <= tMax + 0.001; t += tickStep) {
                ctx.fillText(perfFormatTime(t), x(t), pad.top + plotH + 6);
            }
            if (opts.threshold) {
                const yy = Math.round(y(opts.threshold)) + 0.5;
                ctx.save(); ctx.setLineDash([2, 3]); ctx.strokeStyle = '#e34948';
                ctx.beginPath(); ctx.moveTo(pad.left, yy); ctx.lineTo(pad.left + plotW, yy); ctx.stroke(); ctx.restore();
            }
            if (opts.reference) {
                const yy = Math.round(y(opts.reference)) + 0.5;
                ctx.save(); ctx.setLineDash([4, 4]); ctx.strokeStyle = '#94a3b8';
                ctx.beginPath(); ctx.moveTo(pad.left, yy); ctx.lineTo(pad.left + plotW, yy); ctx.stroke(); ctx.restore();
            }
            ctx.lineWidth = 2; ctx.lineJoin = 'round'; ctx.lineCap = 'round';
            const labels = [];
            series.forEach(s => {
                ctx.strokeStyle = s.color; ctx.beginPath();
                let started = false, last = null;
                points.forEach(p => {
                    const v = p[s.key];
                    if (v === undefined || v === null) return;  // PSS comes every 10 s: join across the gaps
                    if (!started) { ctx.moveTo(x(p.t), y(v)); started = true; } else { ctx.lineTo(x(p.t), y(v)); }
                    last = p;
                });
                ctx.stroke();
                if (opts.directLabels && last) labels.push({ s, v: last[s.key], yy: y(last[s.key]) });
            });
            if (labels.length) {
                labels.sort((a, b) => a.yy - b.yy);
                for (let i = 1; i < labels.length; i++) labels[i].yy = Math.max(labels[i].yy, labels[i - 1].yy + 13);
                ctx.textAlign = 'left'; ctx.textBaseline = 'middle';
                labels.forEach(l => {
                    ctx.fillStyle = l.s.color; ctx.fillRect(pad.left + plotW + 6, l.yy - 4, 8, 8);
                    ctx.fillStyle = labelInk; ctx.fillText(`${l.s.label} ${Math.round(l.v)}`, pad.left + plotW + 18, l.yy);
                });
            }
            (opts.captures || []).forEach(c => {
                const cx = x(c.t), cy = y(c.fps);
                ctx.beginPath(); ctx.moveTo(cx, cy - 7); ctx.lineTo(cx - 5, cy - 14); ctx.lineTo(cx + 5, cy - 14); ctx.closePath();
                ctx.fillStyle = '#e34948'; ctx.fill();
            });
            const hover = perf.hover[canvas.id];
            if (hover !== undefined && points[hover]) {
                const p = points[hover], xx = Math.round(x(p.t)) + 0.5;
                ctx.lineWidth = 1; ctx.strokeStyle = mutedInk;
                ctx.beginPath(); ctx.moveTo(xx, pad.top); ctx.lineTo(xx, pad.top + plotH); ctx.stroke();
                series.forEach(s => {
                    const v = p[s.key];
                    if (v === undefined || v === null) return;
                    ctx.beginPath(); ctx.arc(xx, y(v), 4, 0, Math.PI * 2);
                    ctx.fillStyle = s.color; ctx.fill(); ctx.lineWidth = 2; ctx.strokeStyle = surfaceInk; ctx.stroke();
                });
            }
            canvas._perfGeom = { padLeft: pad.left, plotW, tMax };
        }

        function perfBindHover(canvas, getPoints, getSeries, unit) {
            const tip = canvas.parentElement.querySelector('.perf-tooltip');
            canvas.addEventListener('mousemove', (e) => {
                const points = getPoints(), series = getSeries(), g = canvas._perfGeom;
                if (!points.length || !g) return;
                const rect = canvas.getBoundingClientRect();
                const t = ((e.clientX - rect.left - g.padLeft) / g.plotW) * g.tMax;
                let best = 0;
                points.forEach((p, i) => { if (Math.abs(p.t - t) < Math.abs(points[best].t - t)) best = i; });
                perf.hover[canvas.id] = best;
                // PSS arrives every 10 s: show the latest earlier value for keys this point lacks.
                const p = { ...points[best] };
                for (let i = best - 1; i >= 0 && series.some(s => p[s.key] === undefined); i--) {
                    series.forEach(s => { if (p[s.key] === undefined && points[i][s.key] !== undefined) p[s.key] = points[i][s.key]; });
                }
                tip.innerHTML = `<div class="font-semibold text-gray-700">${perfFormatTime(p.t)}</div>` + series
                    .filter(s => p[s.key] !== undefined && p[s.key] !== null)
                    .map(s => `<div class="flex items-center gap-1.5"><span class="inline-block w-2 h-2 rounded-sm" style="background:${s.color}"></span><span class="text-gray-600">${s.label}</span><span class="ml-auto pl-3 font-semibold text-gray-800">${p[s.key]}${unit}</span></div>`).join('')
                    + (p.frame_max_ms ? `<div class="text-gray-500">Slowest frame ${p.frame_max_ms} ms · jank ${p.jank || 0}</div>` : '')
                    + (p.probe ? '<div class="text-amber-600">Tool read memory this second: not counted in Avg / Low / Jank, no screenshot</div>' : '')
                    + (() => {
                        const c = perf.captures.find(c => Math.abs(c.t - p.t) < 0.6);
                        if (!c) return '';
                        const when = c.offset === undefined ? '' : ` · ${Math.abs(c.offset).toFixed(1)} s ${c.offset < 0 ? 'before' : 'after'} the slowest frame`;
                        return `<div class="text-red-600 font-semibold">▼ Screenshot saved${when}</div>`;
                    })();
                tip.classList.remove('hidden');
                const left = Math.min(e.clientX - rect.left + 12, rect.width - tip.offsetWidth - 4);
                tip.style.left = `${Math.max(4, left)}px`;
                tip.style.top = '8px';
                perfRender();
            });
            canvas.addEventListener('mouseleave', () => { delete perf.hover[canvas.id]; tip.classList.add('hidden'); perfRender(); });
        }

        function perfPercentile(values, q) {
            if (!values.length) return 0;
            const sorted = [...values].sort((a, b) => a - b);
            return sorted[Math.min(sorted.length - 1, Math.floor(q * sorted.length))];
        }

        function perfRender() {
            const fpsCanvas = document.getElementById('perfFpsChart');
            const memCanvas = document.getElementById('perfMemChart');
            if (!fpsCanvas || document.getElementById('tabContentPerformance').classList.contains('hidden')) return;
            const refresh = perf.refreshHz || 60;
            perfDrawChart(fpsCanvas, perf.samples, PERF_FPS_SERIES, {
                minYMax: refresh, reference: perf.refreshHz || 0, threshold: perf.captureThreshold || 0, captures: perf.captures,
            });
            perfRenderMemLegend();
            perfDrawChart(memCanvas, perf.memSamples, perfMemSeries(), { minYMax: 100, directLabels: true });
            // Seconds with our own Android meminfo read (probe) slow the game a little: keep them out of Avg / Low.
            const fpsValues = perf.samples.filter(s => s.fps > 0 && !s.probe).map(s => s.fps);
            const last = perf.samples[perf.samples.length - 1];
            const memKey = perfMemMain().key;
            const pssSamples = perf.memSamples.filter(m => m[memKey]);
            const lastMem = pssSamples[pssSamples.length - 1];
            const set = (id, text) => { document.getElementById(id).textContent = text; };
            const paused = perf.running && perf.error === 'app_not_on_screen';
            set('perfTileFps', paused ? 'Paused' : last ? String(Math.round(last.fps)) : '–');
            set('perfTileAvg', fpsValues.length ? (fpsValues.reduce((a, b) => a + b, 0) / fpsValues.length).toFixed(1) : '–');
            set('perfTileLow', fpsValues.length ? String(Math.round(perfPercentile(fpsValues, 0.05))) : '–');
            // iOS reports FPS per second only, without per-frame times, so jank is Android-only.
            set('perfTileJank', perf.platform === 'ios' ? 'n/a' : perf.samples.length ? String(perf.samples.reduce((a, s) => a + (s.probe ? 0 : (s.jank || 0)), 0)) : '–');
            set('perfTileMem', lastMem ? `${Math.round(lastMem[memKey])} MB` : '–');
            set('perfTileMemPeak', pssSamples.length ? `${Math.round(Math.max(...pssSamples.map(m => m[memKey])))} MB` : '–');
            const lastT = Math.max(last ? last.t : -1, lastMem ? lastMem.t : -1);
            set('perfTileTime', lastT >= 0 ? perfFormatTime(lastT) : '–');
        }

        function perfSetStatus(text, tone) {
            const el = document.getElementById('perfStatus');
            el.textContent = text;
            el.className = `text-xs ml-1 ${tone === 'error' ? 'text-red-600' : tone === 'live' ? 'text-green-700' : 'text-gray-500'}`;
        }

        // While recording, a different game (or device) in the inputs turns Stop into
        // Restart: one click saves the current session and starts the new one.
        function perfWantsRestart() {
            if (!perf.running) return false;
            const pkg = document.getElementById('perfPackageInput').value.trim();
            const device = document.getElementById('perfDeviceSelect').value;
            return (!!pkg && pkg !== perf.sessionPackage) || (!!device && device !== perf.sessionDevice);
        }

        function perfSyncControls(running = perf.running) {
            const btn = document.getElementById('perfStartBtn');
            const restart = running && perfWantsRestart();
            btn.textContent = restart ? 'Restart' : running ? 'Stop' : 'Start';
            btn.title = restart ? 'Save the current session and start recording the game in the box' : '';
            // Clearing deletes the project's folders, so it waits until recording stops.
            document.getElementById('perfClearCapturesBtn').disabled = !!running;
            btn.className = `${restart ? 'bg-amber-500 hover:bg-amber-600' : running ? 'bg-red-500 hover:bg-red-600' : 'bg-indigo-600 hover:bg-indigo-700'} text-white font-semibold py-1.5 px-4 rounded shadow text-xs`;
        }

        function perfAddSamples(list) {
            list.forEach(s => {
                if (s.fps !== undefined) perf.samples.push(s);
                if (s.rss !== undefined || (s.mem && (s.mem.total_pss || s.mem.footprint))) perf.memSamples.push({ t: s.t, rss: s.rss, ...(s.mem || {}) });
            });
        }

        async function perfPoll() {
            try {
                const res = await fetch(`/api/perf/status?since=${perf.session ? perf.total : 0}`);
                const data = await res.json();
                if (perf.viewing) {
                    // A saved session is on screen: keep it, only follow the recorder's state.
                    perf.running = data.running;
                    perf.sessionPackage = data.package || '';
                    perf.sessionDevice = data.device || '';
                    perfSyncControls(data.running);
                    return;
                }
                if (data.session !== perf.session || data.from !== perf.total) {
                    perf.session = data.session; perf.samples = []; perf.memSamples = [];
                    if (data.from !== 0) { perf.total = 0; return perfPoll(); }
                }
                perfAddSamples(data.samples);
                perf.total = data.total;
                perf.running = data.running;
                perf.sessionPackage = data.package || '';
                perf.sessionDevice = data.device || '';
                if (data.session) perf.platform = data.platform || 'android';
                perf.captures = data.captures || [];
                perf.captureThreshold = data.capture_threshold || 0;
                perf.error = data.error || '';
                document.getElementById('perfCaptureCount').textContent = perf.captures.length ? `(${perf.captures.length})` : '';
                perf.refreshHz = data.refresh_hz;
                document.getElementById('perfRefreshInfo').textContent = data.refresh_hz ? `Screen ${Math.round(data.refresh_hz)} Hz (dashed line)` : '';
                perfSyncControls(data.running);
                if (data.running) {
                    const waiting = data.error === 'ios_connecting';
                    perfSetStatus(data.error ? perfErrorText(data.error) : `Recording ${data.package}`, data.error && !waiting ? 'error' : 'live');
                } else if (data.session) {
                    perfSetStatus(`Stopped · ${data.package} · ${perf.samples.length} samples · saved in Recorded sessions`, 'idle');
                }
                perfRender();
            } catch (e) {
                perfSetStatus('Cannot reach the local server.', 'error');
            }
        }

        function perfEnsurePolling() {
            const visible = !document.getElementById('tabContentPerformance').classList.contains('hidden');
            if ((visible || perf.running) && !perf.timer) {
                perf.timer = setInterval(() => {
                    const shown = !document.getElementById('tabContentPerformance').classList.contains('hidden');
                    if (!shown && !perf.running) { clearInterval(perf.timer); perf.timer = null; return; }
                    if (shown) perfPoll();
                }, 1000);
            }
        }

        async function perfLoadDevices() {
            const select = document.getElementById('perfDeviceSelect');
            try {
                const data = await (await fetch('/api/perf/devices')).json();
                const current = select.value;
                const none = data.platform === 'ios' ? 'No iOS device' : 'No Android device';
                select.innerHTML = data.devices.length
                    ? data.devices.map(d => `<option value="${escapeHTML(d.id)}" data-platform="${escapeHTML(d.platform)}">${escapeHTML(d.name)} (${escapeHTML(d.id)})</option>`).join('')
                    : `<option value="">${none}</option>`;
                if (data.devices.some(d => d.id === current)) select.value = current;
                if (!perf.session) { perf.platform = data.platform || 'android'; perfRender(); }
            } catch (e) {
                select.innerHTML = '<option value="">No device</option>';
            }
        }

        function perfOnTabShown() {
            document.getElementById('perfIosToolToast').classList.add('hidden');
            perfCheckIosTool();
            perfLoadDevices();
            perfPoll();
            perfEnsurePolling();
        }

        document.getElementById('perfForegroundBtn').addEventListener('click', async () => {
            const device = document.getElementById('perfDeviceSelect').value;
            if (!device) return perfSetStatus('Connect a device by USB first.', 'error');
            perfSetStatus('Reading the open app…', 'idle');
            const data = await (await fetch(`/api/perf/foreground?device=${encodeURIComponent(device)}`)).json();
            if (data.ok && data.package) {
                document.getElementById('perfPackageInput').value = data.package;
                perfSyncControls();
                perfSetStatus(`Open app: ${data.package}`, 'idle');
            } else {
                perfSetStatus(data.error ? `Could not read the open app: ${perfErrorText(data.error)}` : 'No app is open on the device.', 'error');
            }
        });

        document.getElementById('perfStartBtn').addEventListener('click', async () => {
            if (perf.viewing) perfLeaveSaved(false);
            if (perf.running && !perfWantsRestart()) {
                await fetch('/api/perf/stop', { method: 'POST' });
                perf.running = false;
                return perfPoll();
            }
            const device = document.getElementById('perfDeviceSelect').value;
            const pkg = document.getElementById('perfPackageInput').value.trim();
            if (!device) return perfSetStatus('Connect a device by USB first.', 'error');
            if (!pkg) return perfSetStatus('Enter the package, or use the open app.', 'error');
            const res = await fetch('/api/perf/start', {
                method: 'POST', headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ device, package: pkg, capture_threshold: perfCaptureThresholdValue() }),
            });
            const data = await res.json();
            if (!data.ok) return perfSetStatus('Invalid device or package.', 'error');
            perf.running = true; perf.total = 0; perf.session = 0;
            perfSetStatus(`Starting ${pkg}…`, 'live');
            perfEnsurePolling();
            perfPoll();
        });

        function perfCaptureThresholdValue() {
            if (!document.getElementById('perfCaptureToggle').checked) return 0;
            const v = parseInt(document.getElementById('perfCaptureThreshold').value, 10);
            return Number.isFinite(v) && v >= 1 && v <= 240 ? v : 0;
        }

        ['perfCaptureToggle', 'perfCaptureThreshold'].forEach(id => document.getElementById(id).addEventListener('change', async () => {
            if (!perf.running) return;
            await fetch('/api/perf/capture-threshold', {
                method: 'POST', headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ threshold: perfCaptureThresholdValue() }),
            });
            perfPoll();
        }));

        document.getElementById('perfPresetSelect').addEventListener('change', (e) => {
            if (e.target.value) document.getElementById('perfPackageInput').value = e.target.value;
            e.target.value = '';
            perfSyncControls();
        });
        document.getElementById('perfPackageInput').addEventListener('input', () => perfSyncControls());
        document.getElementById('perfDeviceSelect').addEventListener('change', () => perfSyncControls());

        document.getElementById('perfClearCapturesBtn').addEventListener('click', async () => {
            const pkg = document.getElementById('perfPackageInput').value.trim();
            if (!pkg) return perfSetStatus('Choose the project (package / bundle) whose screenshots to clear.', 'error');
            const summary = await (await fetch(`/api/perf/captures-summary?package=${encodeURIComponent(pkg)}`)).json();
            if (!summary.ok) return perfSetStatus('Invalid package or bundle name.', 'error');
            if (!summary.files && !summary.folders) return perfSetStatus(`No screenshots saved for ${pkg}.`, 'idle');
            const mb = (summary.bytes / 1048576).toFixed(1);
            if (!confirm(`Delete ${summary.files} screenshots (${mb} MB, ${summary.folders} sessions) of ${pkg}?\nOther projects are kept. This cannot be undone.`)) return;
            const res = await fetch('/api/perf/clear-captures', {
                method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ package: pkg }),
            });
            const data = await res.json();
            if (!data.ok) return perfSetStatus(data.error === 'recording' ? 'Stop recording this project before clearing its screenshots.' : 'Could not clear the screenshots.', 'error');
            perfSetStatus(`Deleted ${data.files} screenshots of ${pkg}.`, 'idle');
            perfPoll();
        });

        document.getElementById('perfOpenCapturesBtn').addEventListener('click', async () => {
            const data = await (await fetch('/api/perf/open-captures', {
                method: 'POST', headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify(perf.viewing ? { session: perf.viewing.id } : {}),
            })).json();
            perfSetStatus(data.ok ? `Opened ${data.folder}` : 'Could not open the captures folder.', data.ok ? 'idle' : 'error');
        });

        // --- Recorded sessions: every session is saved as a file; load one to see its charts again ---
        let perfSessionsList = [];

        function perfFormatDate(seconds) {
            const d = new Date(seconds * 1000), pad = n => String(n).padStart(2, '0');
            return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
        }

        function perfRenderSessions() {
            const query = document.getElementById('perfSessionsFilter').value.trim().toLowerCase();
            const rows = perfSessionsList.filter(s => !query || `${s.package} ${s.device_name} ${s.device}`.toLowerCase().includes(query));
            document.getElementById('perfSessionsInfo').textContent = `${rows.length} of ${perfSessionsList.length} sessions`;
            const fmt = v => (v === null || v === undefined ? '–' : v);
            document.getElementById('perfSessionsRows').innerHTML = rows.length ? rows.map(s => `
                <tr class="border-b hover:bg-gray-50">
                    <td class="py-1.5 pr-3 whitespace-nowrap">${perfFormatDate(s.started_at)}${s.recording ? ' <span class="text-green-700 font-semibold">● Recording</span>' : s.complete ? '' : ' <span class="text-amber-700" title="The recording was cut off (unplugged, closed or crashed); data up to the last autosave is kept">· cut off</span>'}</td>
                    <td class="pr-3">${escapeHTML(s.package)}</td>
                    <td class="pr-3">${escapeHTML(s.device_name || s.device)} <span class="text-gray-400">${s.platform === 'ios' ? 'iOS' : 'Android'}</span></td>
                    <td class="pr-3">${perfFormatTime(s.duration)}</td>
                    <td class="pr-3 text-right">${fmt(s.avg_fps)}</td>
                    <td class="pr-3 text-right">${fmt(s.low_fps)}</td>
                    <td class="pr-3 text-right">${s.platform === 'ios' ? 'n/a' : fmt(s.jank)}</td>
                    <td class="pr-3 text-right">${s.peak_memory ? `${Math.round(s.peak_memory)} MB` : '–'}</td>
                    <td class="pr-3 text-right">${s.captures}</td>
                    <td class="text-right whitespace-nowrap">
                        <button type="button" class="perf-session-load bg-indigo-600 hover:bg-indigo-700 text-white font-semibold py-1 px-2.5 rounded" data-id="${escapeHTML(s.id)}">Load</button>
                        <button type="button" class="perf-session-delete border border-red-300 text-red-600 hover:bg-red-50 font-semibold py-1 px-2.5 rounded disabled:opacity-40" data-id="${escapeHTML(s.id)}" ${s.recording ? 'disabled title="Stop recording first"' : ''}>Delete</button>
                    </td>
                </tr>`).join('') : '<tr><td colspan="10" class="py-6 text-center text-gray-500">No saved sessions yet. Every Start is saved automatically.</td></tr>';
        }

        async function perfOpenSessions() {
            document.getElementById('perfSessionsModal').classList.remove('hidden');
            document.getElementById('perfSessionsRows').innerHTML = '<tr><td colspan="10" class="py-6 text-center text-gray-500">Loading…</td></tr>';
            try {
                perfSessionsList = (await (await fetch('/api/perf/sessions')).json()).sessions || [];
            } catch (e) {
                perfSessionsList = [];
            }
            perfRenderSessions();
        }

        async function perfLoadSaved(id) {
            const data = await (await fetch(`/api/perf/sessions/${encodeURIComponent(id)}`)).json();
            if (!data.ok) return perfSetStatus('Could not load that session.', 'error');
            const record = data.session;
            perf.viewing = record.summary || { id: record.id };
            perf.platform = record.platform || 'android';
            perf.samples = []; perf.memSamples = []; perf.hover = {};
            perfAddSamples(record.samples || []);
            perf.captures = record.captures || [];
            perf.captureThreshold = record.capture_threshold || 0;
            perf.refreshHz = record.refresh_hz || 0;
            perf.error = '';
            document.getElementById('perfCaptureCount').textContent = perf.captures.length ? `(${perf.captures.length})` : '';
            document.getElementById('perfRefreshInfo').textContent = perf.refreshHz ? `Screen ${Math.round(perf.refreshHz)} Hz (dashed line)` : '';
            document.getElementById('perfViewInfo').textContent = `${record.package} · ${record.device_name || record.device} · ${perfFormatDate(record.started_at)} · ${perfFormatTime(perf.viewing.duration || 0)}${record.ended_at ? '' : ' · cut off'}`;
            document.getElementById('perfViewBanner').classList.remove('hidden');
            document.getElementById('perfSessionsModal').classList.add('hidden');
            perfSetStatus(perf.running ? 'Recording continues in the background.' : 'Saved session loaded.', 'idle');
            perfRender();
        }

        function perfLeaveSaved(poll = true) {
            perf.viewing = null;
            document.getElementById('perfViewBanner').classList.add('hidden');
            perf.session = 0; perf.total = 0; perf.samples = []; perf.memSamples = []; perf.hover = {};
            perfSetStatus('Live view.', 'idle');
            perfRender();
            if (poll) perfPoll();
        }

        document.getElementById('perfSessionsBtn').addEventListener('click', perfOpenSessions);
        document.getElementById('perfSessionsClose').addEventListener('click', () => document.getElementById('perfSessionsModal').classList.add('hidden'));
        document.getElementById('perfSessionsModal').addEventListener('click', (e) => { if (e.target.id === 'perfSessionsModal') e.target.classList.add('hidden'); });
        document.getElementById('perfSessionsFilter').addEventListener('input', perfRenderSessions);
        document.getElementById('perfViewBackBtn').addEventListener('click', () => perfLeaveSaved());
        document.getElementById('perfSessionsRows').addEventListener('click', async (e) => {
            const load = e.target.closest('.perf-session-load');
            const del = e.target.closest('.perf-session-delete');
            if (load) return perfLoadSaved(load.dataset.id);
            if (!del || del.disabled) return;
            if (!confirm(`Delete the saved session ${del.dataset.id}?\nIts screenshots are kept (use Clear captures for those). This cannot be undone.`)) return;
            const res = await (await fetch('/api/perf/sessions/delete', {
                method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ id: del.dataset.id }),
            })).json();
            if (!res.ok) return perfSetStatus(res.error === 'recording' ? 'Stop recording before deleting this session.' : 'Could not delete the session.', 'error');
            if (perf.viewing && perf.viewing.id === del.dataset.id) perfLeaveSaved();
            perfOpenSessions();
        });

        // --- pymobiledevice3 (iOS) check: banner in the tab, one reminder per machine when iOS is used ---
        const PERF_IOS_TOAST_KEY = 'eventinspector.perfIosToolReminderOff';
        let perfIosTool = null;

        function perfRenderIosTool() {
            const banner = document.getElementById('perfIosToolBanner');
            const missing = perfIosTool && !perfIosTool.installed;
            banner.classList.toggle('hidden', !(missing && perf.platform === 'ios'));
            if (!missing) return;
            const win = perfIosTool.platform === 'windows';
            document.getElementById('perfIosToolTitle').textContent = perfIosTool.outdated
                ? 'pymobiledevice3 trên máy này quá cũ (cần bản 9.30 trở lên) nên chưa đo được iPhone.'
                : 'Máy tính này chưa có pymobiledevice3 nên chưa đo được iPhone.';
            const steps = [];
            if (!perfIosTool.python_found) {
                steps.push(win ? '1. Cài Python 3.10 trở lên từ python.org (tick "Add python.exe to PATH").' : '1. Cài Python 3.10 trở lên từ python.org.');
                steps.push('2. Chạy lệnh cài của nền tảng bên dưới (macOS: Terminal, Windows: Command Prompt), rồi bấm Check again.');
            } else {
                steps.push('Chạy lệnh cài của nền tảng bên dưới (macOS: Terminal, Windows: Command Prompt; khoảng 1 phút), rồi bấm Check again.');
            }
            steps.push('iPhone cần cắm cáp USB. iOS 16 trở lên cần bật Developer Mode (Cài đặt › Quyền riêng tư & Bảo mật).' + (win ? ' Windows cần có iTunes hoặc Apple Devices.' : ''));
            document.getElementById('perfIosToolSteps').innerHTML = steps.map(s => `<div>${escapeHTML(s)}</div>`).join('');
            // One install command per platform; this machine's uses the Python we will look in.
            const commands = [
                { name: 'macOS', current: !win, cmd: (!win && perfIosTool.install_command) || 'python3 -m pip install --user -U pymobiledevice3' },
                { name: 'Windows', current: win, cmd: (win && perfIosTool.install_command) || 'py -m pip install --user -U pymobiledevice3' },
            ];
            document.getElementById('perfIosToolCommands').innerHTML = commands.map(c => `
                <div class="flex flex-wrap items-center gap-2 ${c.current ? '' : 'opacity-70'}">
                    <span class="w-32 font-semibold whitespace-nowrap">${c.name}${c.current ? ' (máy này)' : ''}</span>
                    <code class="bg-white border border-amber-300 rounded px-2 py-1 font-mono text-[11px] select-all">${escapeHTML(c.cmd)}</code>
                    <button type="button" class="perf-ios-copy bg-white hover:bg-amber-100 border border-amber-400 font-semibold py-1 px-2.5 rounded" data-cmd="${escapeHTML(c.cmd)}">Copy</button>
                </div>`).join('');
            document.getElementById('perfIosToolInfo').textContent = perfIosTool.python_found ? `Python ${perfIosTool.python_version}: ${perfIosTool.python_found}` : 'Chưa tìm thấy Python 3.9+';
        }

        async function perfCheckIosTool(refresh = false) {
            try {
                perfIosTool = await (await fetch(`/api/perf/ios-tool${refresh ? '?refresh=1' : ''}`)).json();
            } catch (e) {
                return;
            }
            perfRenderIosTool();
            let reminderOff = false;
            try { reminderOff = localStorage.getItem(PERF_IOS_TOAST_KEY) === '1'; } catch (e) {}
            const toast = document.getElementById('perfIosToolToast');
            const inPerformance = !document.getElementById('tabContentPerformance').classList.contains('hidden');
            // Only machines that use iOS get the reminder; Android needs nothing extra.
            const onIos = typeof activePlatform !== 'undefined' && activePlatform === 'ios';
            toast.classList.toggle('hidden', !(perfIosTool && !perfIosTool.installed && !reminderOff && !inPerformance && onIos));
        }

        document.getElementById('perfIosToolCommands').addEventListener('click', async (e) => {
            const btn = e.target.closest('.perf-ios-copy');
            if (!btn) return;
            const ok = await copyTextToClipboard(btn.dataset.cmd);
            if (!ok) {
                // Select the command so Ctrl/Cmd+C works by hand.
                const code = btn.parentElement.querySelector('code');
                const range = document.createRange();
                range.selectNodeContents(code);
                const selection = window.getSelection();
                selection.removeAllRanges();
                selection.addRange(range);
            }
            btn.textContent = ok ? 'Copied' : 'Selected: press Ctrl+C';
            setTimeout(() => { btn.textContent = 'Copy'; }, ok ? 1500 : 4000);
        });
        document.getElementById('perfIosToolRecheck').addEventListener('click', async () => {
            const btn = document.getElementById('perfIosToolRecheck');
            btn.disabled = true; btn.textContent = 'Checking…';
            await perfCheckIosTool(true);
            btn.disabled = false; btn.textContent = 'Check again';
            if (perfIosTool && perfIosTool.installed) perfSetStatus(`pymobiledevice3 ${perfIosTool.version} found. iOS is ready.`, 'live');
        });
        document.getElementById('perfIosToastHide').addEventListener('click', () => {
            try { localStorage.setItem(PERF_IOS_TOAST_KEY, '1'); } catch (e) {}
            document.getElementById('perfIosToolToast').classList.add('hidden');
        });
        document.getElementById('perfIosToastShow').addEventListener('click', () => {
            document.getElementById('perfIosToolToast').classList.add('hidden');
            switchTab('Performance');
        });

        // Plain-language help: click the ? (or hover the item for 3 s); click outside or Esc closes it
        const PERF_HELP_HOVER_MS = 3000;
        const PERF_HELP = {
            device: ['Device', 'Điện thoại cắm cáp USB để đo. Danh sách theo nền tảng đang chọn ở trên (Android hoặc iOS). iPhone cần cài pymobiledevice3 trên máy tính; iOS 16 trở lên cần bật thêm Developer Mode.'],
            package: ['Package / Bundle', 'Game cần đo. Android: package, ví dụ com.indiez.nonogram. iOS: tên bundle giống tab Package Logcat, ví dụ PixelArt. Bấm "Use open app" hoặc chọn ở Quick select để tự điền.'],
            preset: ['Quick select', 'Chọn nhanh project từ danh sách của tab Package Logcat; tự đổi theo nền tảng đang chọn (Android/iOS).'],
            foreground: ['Use open app', 'Tự điền Package bằng app đang mở trên điện thoại. Mở game trên máy trước rồi bấm nút này.'],
            start: ['Start / Stop / Restart', 'Bắt đầu hoặc dừng ghi. Khi đang ghi, tool đo mỗi giây một lần. Đang ghi mà đổi game (Use open app, Quick select hoặc gõ tên) hay đổi máy thì nút thành Restart: bấm là lưu phiên cũ và bắt đầu phiên mới cho game mới, chart bắt đầu lại từ đầu.'],
            capture: ['Capture when FPS ≤', 'Bật ô này để tool tự chụp màn hình điện thoại khi FPS giảm bằng hoặc thấp hơn con số đã đặt. Hai lần chụp cách nhau ít nhất 5 giây. Gợi ý: máy 60Hz đặt khoảng 40. Khi bật ô này tool chụp sẵn liên tục (khoảng 1 ảnh/giây) và lưu đúng ảnh trong giây bị tụt, không phải ảnh sau khi game đã hồi lại. Trên Android việc chụp sẵn làm tăng nhẹ số Jank (khoảng 0,4 khung/giây); tắt ô này khi cần đo Jank chính xác. Tên ảnh: <thời điểm>_fps<FPS trung bình của giây đó>_slow<khung chậm nhất, ms> (slow chỉ có trên Android). Số FPS game tự hiện trên màn hình là của khung hình lúc đó nên thường khác số trung bình. Giây tool đang đọc RAM chi tiết (Android, mỗi 10 giây) không bao giờ bị chụp.'],
            sessions: ['Recorded sessions', 'Mỗi lần bấm Start, phiên đo được tự lưu thành một file (lưu mỗi 10 giây và lưu lần cuối khi Stop), nên rút cáp, tắt app hay app bị crash giữa chừng vẫn giữ được dữ liệu. Mở danh sách để Load xem lại chart, hoặc Delete. Khi đang xem phiên cũ, bấm "Back to live" để quay lại phiên đang đo.'],
            clear_captures: ['Clear captures', 'Xoá toàn bộ ảnh đã chụp của project đang chọn ở ô Package / Bundle (mọi phiên của project đó). Ảnh của project khác giữ nguyên. Tool hỏi xác nhận trước khi xoá và không xoá được khi đang ghi project đó.'],
            open_captures: ['Open captures', 'Mở thư mục chứa ảnh đã chụp trong phiên này. Số trong ngoặc là số ảnh. Thư mục mở trên máy tính đang chạy tool.'],
            fps_now: ['FPS now', 'Số khung hình game vẽ được trong 1 giây vừa rồi. Càng cao càng mượt; máy 60Hz tối đa khoảng 60. 0 nghĩa là game không vẽ: đang có quảng cáo/màn khác che, app ở nền hoặc game tạm dừng; các giây 0 FPS không tính vào Avg/Low. Trên iOS là FPS của cả màn hình, nên hãy để game ở trên cùng khi đo.'],
            fps_avg: ['Avg FPS', 'FPS trung bình từ lúc bấm Start. Cho biết nhìn chung cả phiên chơi có mượt không. Trên Android không tính những giây tool đang đọc RAM chi tiết (lần đọc đó làm game khựng nhẹ).'],
            fps_low: ['Low FPS (5%)', 'Mức FPS của những giây tệ nhất: cứ 100 giây thì khoảng 5 giây thấp hơn mức này. Quan trọng hơn Avg: Avg cao mà Low thấp nghĩa là thỉnh thoảng vẫn giật rõ.'],
            jank: ['Jank frames', 'Số lần game bị khựng: một khung hình chậm gấp đôi bình thường (và trên 25 ms). Người chơi thấy đó là một cái giật cục. Càng ít càng tốt. Chỉ có trên Android; iOS không cho biết thời gian từng khung hình nên hiện n/a.'],
            mem_now: ['Memory now', 'Lượng RAM game đang chiếm. Đây là số chính để theo dõi bộ nhớ. Android: PSS, cập nhật mỗi 10 giây. iOS: Footprint, cập nhật mỗi giây.'],
            mem_peak: ['Peak memory', 'Mức RAM cao nhất trong cả phiên. Quá cao thì máy yếu dễ tự tắt game do hết RAM.'],
            duration: ['Duration', 'Thời gian đã ghi của phiên này.'],
            fps_chart: ['Biểu đồ FPS', 'FPS theo từng giây. Đường gạch xám: mức tối đa của màn hình (chỉ Android). Đường chấm đỏ: ngưỡng chụp ảnh. Tam giác đỏ ▼: lúc đã chụp màn hình. Rê chuột lên biểu đồ để xem số từng giây. FPS tụt khi game đứng yên thường là bình thường (game tự hạ FPS để tiết kiệm pin).'],
            mem_chart: ['Biểu đồ Memory', 'RAM của game theo thời gian (MB). Đường tăng đều mãi không giảm khi chơi lâu hoặc chuyển màn nhiều lần có thể là rò bộ nhớ (memory leak); chơi lâu sẽ crash. Bấm ? cạnh tên từng đường để xem ý nghĩa.'],
            mem_total_pss: ['Total PSS', 'Tổng RAM game dùng (số trên ô Memory). Đo mỗi 10 giây vì đo dày hơn làm game khựng nhẹ.'],
            mem_graphics: ['Graphics', 'RAM cho hình ảnh: texture, hiệu ứng, UI. Game Unity thường dùng phần này nhiều nhất. Nhảy vọt khi vào màn hoặc popup nào thì màn đó nạp hình nặng.'],
            mem_native: ['Native', 'RAM của engine Unity và các thư viện bên trong game, ví dụ SDK quảng cáo.'],
            mem_java: ['Java', 'RAM của phần Android/Java, thường do các SDK như ads, analytics, Firebase. Tăng lúc hiện quảng cáo là do SDK quảng cáo.'],
            mem_rss: ['RSS', 'Một cách đo RAM khác, cập nhật mỗi giây, thường cao hơn PSS một chút. Dùng để xem xu hướng tăng giảm từng giây giữa hai lần đo PSS.'],
            mem_footprint: ['Footprint', 'RAM game đang chiếm theo cách iOS tính (giống số "Memory" trong Xcode). iOS tắt game khi số này vượt giới hạn của máy, nên đây là số quan trọng nhất trên iPhone.'],
            mem_resident: ['Resident', 'Phần RAM của game đang thật sự nằm trong bộ nhớ lúc này. Thường thấp hơn Footprint vì iOS nén bớt phần ít dùng. Dùng để xem xu hướng.'],
        };
        const perfHelp = { pop: null, anchor: null, pinned: false, timer: 0 };

        function perfShowHelp(key, anchor, pinned) {
            const entry = PERF_HELP[key];
            if (!entry) return;
            perfHideHelp();
            const pop = perfHelp.pop || (perfHelp.pop = Object.assign(document.createElement('div'), { id: 'perfHelpPop', role: 'tooltip' }));
            if (!pop.isConnected) document.body.appendChild(pop);
            pop.innerHTML = '<div class="perf-help-title"></div><div></div>';
            pop.firstChild.textContent = entry[0];
            pop.lastChild.textContent = entry[1];
            pop.style.left = '0px'; pop.style.top = '0px';
            pop.classList.remove('hidden');
            const r = anchor.getBoundingClientRect();
            const w = pop.offsetWidth, h = pop.offsetHeight;
            const left = Math.max(8, Math.min(r.left, window.innerWidth - w - 8));
            const top = r.bottom + 6 + h <= window.innerHeight - 8 ? r.bottom + 6 : Math.max(8, r.top - h - 6);
            pop.style.left = `${left}px`; pop.style.top = `${top}px`;
            perfHelp.anchor = anchor;
            perfHelp.pinned = pinned;
            const btn = anchor.matches('.perf-help-btn') ? anchor : null;
            if (btn) btn.setAttribute('aria-expanded', 'true');
        }

        function perfHideHelp() {
            clearTimeout(perfHelp.timer);
            if (perfHelp.pop) perfHelp.pop.classList.add('hidden');
            document.querySelectorAll('.perf-help-btn[aria-expanded="true"]').forEach(b => b.setAttribute('aria-expanded', 'false'));
            perfHelp.anchor = null;
            perfHelp.pinned = false;
        }

        function perfInitHelp() {
            document.querySelectorAll('#tabContentPerformance [data-perf-help]').forEach(host => {
                if (host.dataset.perfHelpReady) return;
                host.dataset.perfHelpReady = '1';
                const key = host.dataset.perfHelp;
                const btn = document.createElement('button');
                btn.type = 'button';
                btn.className = 'perf-help-btn';
                btn.textContent = '?';
                btn.dataset.perfHelpKey = key;
                btn.setAttribute('aria-label', `What is ${PERF_HELP[key] ? PERF_HELP[key][0] : key}?`);
                btn.setAttribute('aria-expanded', 'false');
                // Buttons and the capture <label> can't hold another button, so the ? goes right after them
                const label = host.querySelector('.perf-tile-label');
                if (label) label.appendChild(btn);
                else if (host.matches('button, label, select, input')) host.insertAdjacentElement('afterend', btn);
                else host.appendChild(btn);
                host.addEventListener('mouseenter', () => {
                    clearTimeout(perfHelp.timer);
                    if (perfHelp.pinned) return;
                    perfHelp.timer = setTimeout(() => perfShowHelp(key, host, false), PERF_HELP_HOVER_MS);
                });
                host.addEventListener('mouseleave', () => {
                    clearTimeout(perfHelp.timer);
                    if (!perfHelp.pinned && perfHelp.anchor === host) perfHideHelp();
                });
            });
        }

        document.addEventListener('click', (e) => {
            const btn = e.target.closest('.perf-help-btn');
            if (btn) {
                e.preventDefault();
                const reopen = !(perfHelp.pinned && perfHelp.anchor === btn);
                perfHideHelp();
                if (reopen) perfShowHelp(btn.dataset.perfHelpKey, btn, true);
                return;
            }
            if (perfHelp.anchor && !(perfHelp.pop && perfHelp.pop.contains(e.target))) perfHideHelp();
        });
        document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && perfHelp.anchor) perfHideHelp(); });
        window.addEventListener('scroll', () => { if (perfHelp.anchor) perfHideHelp(); }, true);

        // Plugging a device in (or switching platform) while the tab is open refreshes the device list.
        // device_status arrives every discovery pass: reload only when the list really changed.
        let perfDeviceKey = '';
        socket.on('device_status', (status) => {
            const key = `${status?.platform}:${(status?.connected_devices || []).map(d => d.id).sort().join(',')}`;
            if (key === perfDeviceKey) return;
            const platformChanged = perfDeviceKey.split(':')[0] !== String(status?.platform);
            perfDeviceKey = key;
            if (platformChanged) {
                if (status?.platform === 'ios') perfCheckIosTool();
                else document.getElementById('perfIosToolToast').classList.add('hidden');
            }
            if (!document.getElementById('tabContentPerformance').classList.contains('hidden')) perfLoadDevices();
        });

        perfBindHover(document.getElementById('perfFpsChart'), () => perf.samples, () => PERF_FPS_SERIES, '');
        perfBindHover(document.getElementById('perfMemChart'), () => perf.memSamples, perfMemSeries, ' MB');
        perfRenderMemLegend();
        perfInitHelp();
        window.addEventListener('resize', perfRender);
    </script>
</body>
</html>
"""

UI_SETTINGS_FILENAME = "ui_settings.json"
UI_ZOOM_LEVELS = (0.7, 0.75, 0.8, 0.85, 0.9, 1.0, 1.1, 1.25, 1.4)
# Default text size for users who never picked one (A-/A+ still go 70-140%).
UI_DEFAULT_ZOOM = 0.85
UI_THEMES = ("light", "dark")


def _ui_settings_path():
    return os.path.join(_user_data_dir(), UI_SETTINGS_FILENAME)


def _read_stored_ui_settings():
    """Only the values the user chose; anything missing uses the default."""
    stored = {}
    try:
        with open(_ui_settings_path(), "r", encoding="utf-8") as handle:
            raw = json.load(handle)
        if isinstance(raw, dict):
            try:
                zoom = float(raw.get("zoom"))
                if zoom in UI_ZOOM_LEVELS:
                    stored["zoom"] = zoom
            except (TypeError, ValueError):
                pass
            if isinstance(raw.get("hide_top"), bool):
                stored["hide_top"] = raw["hide_top"]
            if raw.get("theme") in UI_THEMES:
                stored["theme"] = raw["theme"]
            if isinstance(raw.get("ios_os_trace"), bool):
                stored["ios_os_trace"] = raw["ios_os_trace"]
    except (OSError, ValueError):
        pass
    return stored


def _load_ui_settings():
    """Per-machine UI preferences (the desktop webview drops localStorage)."""
    return {"zoom": UI_DEFAULT_ZOOM, "hide_top": False, "theme": "light", "ios_os_trace": False,
            **_read_stored_ui_settings()}


@app.post('/api/ui-settings')
def ui_settings_api():
    payload = request.get_json(silent=True)
    if not isinstance(payload, dict) or not ({"zoom", "hide_top", "theme", "ios_os_trace"} & payload.keys()):
        return jsonify({"ok": False, "error": "invalid_settings"}), 400
    stored = _read_stored_ui_settings()
    if "zoom" in payload:
        try:
            zoom = float(payload["zoom"])
        except (TypeError, ValueError):
            return jsonify({"ok": False, "error": "invalid_zoom"}), 400
        if zoom not in UI_ZOOM_LEVELS:
            return jsonify({"ok": False, "error": "invalid_zoom"}), 400
        stored["zoom"] = zoom
    if "hide_top" in payload:
        if not isinstance(payload["hide_top"], bool):
            return jsonify({"ok": False, "error": "invalid_hide_top"}), 400
        stored["hide_top"] = payload["hide_top"]
    if "theme" in payload:
        if payload["theme"] not in UI_THEMES:
            return jsonify({"ok": False, "error": "invalid_theme"}), 400
        stored["theme"] = payload["theme"]
    restart_ios_readers = False
    if "ios_os_trace" in payload:
        if not isinstance(payload["ios_os_trace"], bool):
            return jsonify({"ok": False, "error": "invalid_ios_os_trace"}), 400
        restart_ios_readers = payload["ios_os_trace"] != _load_ui_settings()["ios_os_trace"]
        stored["ios_os_trace"] = payload["ios_os_trace"]
    # Write only what the user changed, so a later default (e.g. a new
    # default zoom) still reaches users who never picked a zoom level.
    path = _ui_settings_path()
    os.makedirs(os.path.dirname(path), exist_ok=True)
    tmp_path = f"{path}.tmp"
    with open(tmp_path, "w", encoding="utf-8") as handle:
        json.dump(stored, handle)
    os.replace(tmp_path, path)
    if restart_ios_readers:
        # The device manager starts the readers again with the new mode.
        _restart_ios_log_readers()
    if "ios_os_trace" in payload:
        # Every open window shows the same mode, so a stale button never
        # turns the mode the wrong way.
        socketio.emit('ios_os_trace_mode', {'on': stored["ios_os_trace"]})
    return jsonify({"ok": True, **_load_ui_settings()})


def _device_list_payload():
    """Every known device: shared names, names only this computer has, and connected phones without a name."""
    with lock:
        connected = {str(item.get("id")): item.get("platform") for item in connected_devices_info if item.get("id")}
    shared = _shared_device_names()
    if not shared:
        shared = {device_id: {"name": name, "platform": platform}
                  for platform, names in (("android", DEVICE_NAMES), ("ios", IOS_DEVICE_NAMES))
                  for device_id, name in names.items()}
    rows = {device_id: {"id": device_id, **item, "shared": True} for device_id, item in shared.items()}
    for device_id, item in _custom_device_names().items():
        rows.setdefault(device_id, {"id": device_id, **item, "shared": False})
    for device_id, platform in connected.items():
        rows.setdefault(device_id, {"id": device_id, "name": "", "platform": platform, "shared": False})
    for device_id, row in rows.items():
        row["connected"] = device_id in connected
    return sorted(rows.values(), key=lambda row: (not row["connected"], row["platform"], row["name"].casefold(), row["id"]))


def _refresh_connected_device_names():
    """Show a new name at once instead of on the next device pass."""
    global connected_devices_info
    with lock:
        platform = active_platform
        ids = [item.get("id") for item in connected_devices_info if item.get("platform") == platform]
    devices = [_make_device_info(device_id, platform) for device_id in ids]
    if not devices:
        return
    with lock:
        if active_platform != platform:
            return
        connected_devices_info = devices
    socketio.emit('device_status', {"platform": platform, "connected_devices": devices})


@app.get('/api/devices/names')
def api_device_names():
    if request.args.get("refresh") == "1":
        _refresh_shared_device_names()
    return jsonify({"ok": True, "devices": _device_list_payload()})


@app.post('/api/devices/names')
def api_save_device_name():
    """Add a device or rename one for every computer: {"id", "name", "platform"}."""
    payload = request.get_json(silent=True)
    payload = payload if isinstance(payload, dict) else {}
    platform = payload.get("platform")
    device_id = str(payload.get("id") or "").strip()
    name = " ".join(str(payload.get("name") or "").split())
    if platform not in ("android", "ios"):
        return jsonify({"ok": False, "error": "Chọn Android hoặc iOS."}), 400
    if platform == "ios":
        device_id = _normalize_ios_udid(device_id)
        if not re.fullmatch(r"[0-9A-F]{8}-[0-9A-F]{16}|[0-9a-f]{40}", device_id):
            return jsonify({"ok": False, "error": "ID iOS (UDID) phải có 24 hoặc 40 ký tự 0-9, A-F."}), 400
    elif not re.fullmatch(r"[A-Za-z0-9._:\-]{3,80}", device_id):
        return jsonify({"ok": False, "error": "ID Android không đúng: lấy đúng ID mà lệnh adb devices hiện ra."}), 400
    if not name:
        return jsonify({"ok": False, "error": "Nhập tên device."}), 400
    if len(name) > CUSTOM_DEVICE_NAME_MAX or re.search(r"[<>&\"`]", name):
        return jsonify({"ok": False, "error": f"Tên tối đa {CUSTOM_DEVICE_NAME_MAX} ký tự và không có các dấu < > & \" `"}), 400
    error = _write_shared_device_name({"action": "set", "id": device_id, "name": name, "platform": platform})
    if error:
        return jsonify({"ok": False, "error": error}), 502
    _forget_custom_device_name(device_id)
    _refresh_connected_device_names()
    return jsonify({"ok": True, "id": device_id, "devices": _device_list_payload()})


@app.post('/api/devices/names/delete')
def api_delete_device_name():
    """Remove a device from the shared list for every computer."""
    payload = request.get_json(silent=True)
    device_id = str((payload if isinstance(payload, dict) else {}).get("id") or "").strip()
    shared = _shared_device_names().get(device_id)
    if not shared and not _custom_device_name(device_id):
        return jsonify({"ok": False, "error": "Device này không có trong danh sách."}), 404
    if shared:
        error = _write_shared_device_name({"action": "delete", "id": device_id, "platform": shared["platform"]})
        if error:
            return jsonify({"ok": False, "error": error}), 502
    _forget_custom_device_name(device_id)
    _refresh_connected_device_names()
    return jsonify({"ok": True, "devices": _device_list_payload()})


# --- Package Log quick filters (user-editable, saved per machine) ---
# These are the user's own UI settings, not preset data: they live in the
# data directory next to ui_settings.json and never ship with a release.
# Android and iOS keep separate lists in separate files.  A filter works like
# the filter boxes above the table: Tag (Android only) must appear in the
# tag; Message 1 and Message 2 must each appear somewhere in the log line.
PACKAGE_QUICK_FILTER_PLATFORMS = ("android", "ios")
PACKAGE_QUICK_FILTER_FIELDS = ("tag", "message1", "message2", "message3")
PACKAGE_QUICK_FILTER_MAX = 30
DEFAULT_PACKAGE_QUICK_FILTERS = {
    "android": (
        {"id": "integrationhelper", "name": "Integrationhelper", "tag": "integrationhelper", "message1": "", "message2": "", "message3": ""},
        {"id": "appmetrica", "name": "Appmetrica", "tag": "appmetrica", "message1": "", "message2": "", "message3": ""},
        {"id": "adjust", "name": "Adjust", "tag": "adjust", "message1": "", "message2": "", "message3": ""},
        {"id": "bidding", "name": "Mediation", "tag": "", "message1": "[ad,", "message2": "", "message3": ""},
        {"id": "applovinsdk", "name": "Applovinsdk", "tag": "", "message1": "applovinsdk", "message2": "", "message3": ""},
        {"id": "event_tracking", "name": "Event tracking", "tag": "", "message1": "TrackingService->Track:", "message2": '"EventName":"', "message3": ""},
        {"id": "ads_event", "name": "Ads Event", "tag": "", "message1": "TrackingService->Track:", "message2": '"EventName":"ad', "message3": ""},
    ),
    "ios": (
        {"id": "integrationhelper", "name": "Integrationhelper", "tag": "", "message1": "integrationhelper", "message2": "", "message3": ""},
        {"id": "appmetrica", "name": "Appmetrica", "tag": "", "message1": "appmetrica", "message2": "", "message3": ""},
        {"id": "adjust", "name": "Adjust", "tag": "", "message1": "adjust]", "message2": "", "message3": ""},
        {"id": "bidding", "name": "Mediation", "tag": "", "message1": "[ad,", "message2": "", "message3": ""},
        {"id": "applovinsdk", "name": "Applovinsdk", "tag": "", "message1": "applovinsdk", "message2": "", "message3": ""},
        {"id": "event_tracking", "name": "Event tracking", "tag": "", "message1": "TrackingService->Track:", "message2": '"EventName":"', "message3": ""},
        {"id": "ads_event", "name": "Ads Event", "tag": "", "message1": "TrackingService->Track:", "message2": '"EventName":"ad', "message3": ""},
    ),
}
_PACKAGE_QUICK_FILTER_ID_RE = re.compile(r"^[A-Za-z0-9_-]{1,40}$")


def _default_export_dir(fallback_dir):
    """Exports open the save dialog in the user's Downloads folder.

    Falls back to the app's own exports folder when Downloads does not exist.
    """
    downloads = os.path.join(os.path.expanduser("~"), "Downloads")
    if os.path.isdir(downloads):
        return downloads
    os.makedirs(fallback_dir, exist_ok=True)
    return fallback_dir


def _quick_filter_platform(value):
    return "ios" if value == "ios" else "android"


def _package_quick_filters_path(platform):
    return os.path.join(_user_data_dir(), f"package_quick_filters_{_quick_filter_platform(platform)}.json")


def _default_package_quick_filters(platform):
    return [dict(item) for item in DEFAULT_PACKAGE_QUICK_FILTERS[_quick_filter_platform(platform)]]


def _validate_package_quick_filters(items, platform):
    """Return (filters, error) with every filter normalized."""
    platform = _quick_filter_platform(platform)
    if not isinstance(items, list):
        return None, "filters_must_be_a_list"
    if len(items) > PACKAGE_QUICK_FILTER_MAX:
        return None, "too_many_filters"
    filters, seen_ids = [], set()
    for item in items:
        if not isinstance(item, dict):
            return None, "invalid_filter"
        filter_id = str(item.get("id") or "")
        name = str(item.get("name") or "").strip()
        if not _PACKAGE_QUICK_FILTER_ID_RE.match(filter_id) or filter_id in seen_ids:
            return None, "invalid_filter_id"
        if not name or len(name) > 40:
            return None, "invalid_filter_name"
        values = {}
        for field in PACKAGE_QUICK_FILTER_FIELDS:
            raw = item.get(field, "")
            if not isinstance(raw, str) or len(raw) > 200:
                return None, "invalid_filter_text"
            values[field] = raw.strip()
        if platform == "ios" and values["tag"]:
            # iOS logs have no tag.
            return None, "ios_filter_has_no_tag"
        if not any(values.values()):
            return None, "filter_needs_text"
        seen_ids.add(filter_id)
        filters.append({"id": filter_id, "name": name, **values})
    return filters, None


def _write_package_quick_filters(platform, filters, seen_defaults):
    path = _package_quick_filters_path(platform)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    tmp_path = f"{path}.tmp"
    with open(tmp_path, "w", encoding="utf-8") as handle:
        json.dump({"version": 2, "platform": _quick_filter_platform(platform), "filters": filters,
                   "seen_defaults": sorted(set(seen_defaults))}, handle, ensure_ascii=False, indent=2)
    os.replace(tmp_path, path)


def _backup_broken_package_quick_filters(path):
    """Keep an unreadable filters file instead of letting a later Save overwrite it."""
    backup = f"{path}.broken-{time.strftime('%Y%m%d-%H%M%S')}"
    try:
        os.replace(path, backup)
        logging.warning("Quick filter file was unreadable; kept it as %s", backup)
    except OSError:
        logging.exception("Could not back up broken quick filter file %s", path)


def _load_package_quick_filters(platform):
    """Saved filters for one platform, or its defaults when nothing is saved.

    The user's list is never overwritten by an update.  Defaults added in a
    newer release are appended once (tracked in seen_defaults), so a default
    the user deleted does not come back.
    """
    path = _package_quick_filters_path(platform)
    defaults = _default_package_quick_filters(platform)
    try:
        with open(path, "r", encoding="utf-8") as handle:
            stored = json.load(handle)
    except FileNotFoundError:
        return defaults, True
    except (OSError, ValueError):
        _backup_broken_package_quick_filters(path)
        return defaults, True
    filters, error = _validate_package_quick_filters(stored.get("filters") if isinstance(stored, dict) else None, platform)
    if error:
        _backup_broken_package_quick_filters(path)
        return defaults, True
    seen = stored.get("seen_defaults")
    needs_write = not isinstance(seen, list)
    if needs_write:
        # Saved before seen_defaults existed: every current default counts as
        # seen, and that is recorded now so a later release can tell its new
        # defaults apart.
        seen = [item["id"] for item in defaults]
    seen = {str(item) for item in seen}
    existing_ids = {item["id"] for item in filters}
    new_defaults = [item for item in defaults if item["id"] not in seen and item["id"] not in existing_ids]
    if new_defaults and len(filters) + len(new_defaults) <= PACKAGE_QUICK_FILTER_MAX:
        filters = filters + new_defaults
        seen |= {item["id"] for item in new_defaults}
        needs_write = True
    if needs_write:
        try:
            _write_package_quick_filters(platform, filters, seen)
        except OSError:
            logging.exception("Could not save the quick filter list")
    return filters, False


def _package_quick_filter_sql(filter_id, platform):
    """SQL clause for one saved quick filter, or (None, None) when unknown.

    Same rules as the live view.  instr() keeps the text literal (LIKE would
    treat _ and % as wildcards).
    """
    filters, _ = _load_package_quick_filters(platform)
    item = next((f for f in filters if f["id"] == filter_id), None)
    if item is None:
        return None, None
    whole_log = ("raw_log", "message", "tag", "device_name")
    checks = [(item["tag"], ("tag",)), (item["message1"], whole_log), (item["message2"], whole_log), (item["message3"], whole_log)]
    clause, params = "", []
    for text, columns in checks:
        if not text:
            continue
        # Never case sensitive.
        parts = [f"instr(lower(coalesce({col}, '')), ?) > 0" for col in columns]
        params.extend([text.lower()] * len(columns))
        clause += " AND (" + " OR ".join(parts) + ")"
    return clause, params


@app.get('/api/package-quick-filters')
def package_quick_filters_get_api():
    platform = _quick_filter_platform(request.args.get("platform"))
    filters, is_default = _load_package_quick_filters(platform)
    return jsonify({"ok": True, "platform": platform, "filters": filters, "is_default": is_default,
                    "defaults": _default_package_quick_filters(platform)})


@app.post('/api/package-quick-filters')
def package_quick_filters_save_api():
    payload = request.get_json(silent=True)
    if not isinstance(payload, dict) or payload.get("platform") not in PACKAGE_QUICK_FILTER_PLATFORMS:
        return jsonify({"ok": False, "error": "invalid_platform"}), 400
    platform = payload["platform"]
    path = _package_quick_filters_path(platform)
    if payload.get("reset") is True:
        try:
            os.remove(path)
        except FileNotFoundError:
            pass
        filters, is_default = _load_package_quick_filters(platform)
        return jsonify({"ok": True, "platform": platform, "filters": filters, "is_default": is_default})
    filters, error = _validate_package_quick_filters(payload.get("filters"), platform)
    if error:
        return jsonify({"ok": False, "error": error}), 400
    _write_package_quick_filters(platform, filters, [item["id"] for item in _default_package_quick_filters(platform)])
    return jsonify({"ok": True, "platform": platform, "filters": filters, "is_default": False})


PACKAGE_QUICK_FILTER_EXPORT_KIND = "eventinspector_package_quick_filters"


@app.post('/api/package-quick-filters/export')
def package_quick_filters_export_api():
    """Write a filter list to a JSON file the user picks (backup / share)."""
    payload = request.get_json(silent=True)
    if not isinstance(payload, dict) or payload.get("platform") not in PACKAGE_QUICK_FILTER_PLATFORMS:
        return jsonify({"ok": False, "error": "invalid_platform"}), 400
    platform = payload["platform"]
    filters, error = _validate_package_quick_filters(payload.get("filters"), platform)
    if error:
        return jsonify({"ok": False, "error": error}), 400
    filename = f"quick_filters_{platform}_{time.strftime('%Y%m%d_%H%M%S')}.json"
    document = {"kind": PACKAGE_QUICK_FILTER_EXPORT_KIND, "version": 2, "platform": platform, "filters": filters}
    if payload.get("download") is True:
        # Opened in a browser (no app window): the page saves the file itself
        # so the browser can ask where to put it.
        return jsonify({"ok": True, "filename": filename, "count": len(filters),
                        "content": json.dumps(document, ensure_ascii=False, indent=2)})
    export_dir = _default_export_dir(os.path.join(_user_data_dir(), "exports"))
    path = os.path.join(export_dir, filename)
    try:
        if webview and getattr(webview, "windows", None):
            selected = webview.windows[0].create_file_dialog(
                webview.SAVE_DIALOG,
                directory=export_dir,
                save_filename=filename,
                file_types=("JSON files (*.json)", "All files (*.*)"),
            )
            if not selected:
                return jsonify({"ok": False, "cancelled": True})
            path = selected[0] if isinstance(selected, (list, tuple)) else selected
    except Exception:
        logging.exception("Quick filter save dialog failed")
    tmp_path = f"{path}.tmp"
    with open(tmp_path, "w", encoding="utf-8") as handle:
        json.dump(document, handle, ensure_ascii=False, indent=2)
    os.replace(tmp_path, path)
    return jsonify({"ok": True, "path": path, "count": len(filters)})


@app.post('/api/package-quick-filters/import')
def package_quick_filters_import_api():
    """Validate an exported filter file; the editor shows it and the user saves."""
    payload = request.get_json(silent=True)
    if not isinstance(payload, dict) or payload.get("platform") not in PACKAGE_QUICK_FILTER_PLATFORMS:
        return jsonify({"ok": False, "error": "invalid_platform"}), 400
    data = payload.get("data")
    if not isinstance(data, dict) or not isinstance(data.get("filters"), list):
        return jsonify({"ok": False, "error": "not_a_quick_filter_file"}), 400
    file_platform = data.get("platform")
    if file_platform in PACKAGE_QUICK_FILTER_PLATFORMS and file_platform != payload["platform"]:
        return jsonify({"ok": False, "error": "wrong_platform", "file_platform": file_platform}), 400
    filters, error = _validate_package_quick_filters(data["filters"], payload["platform"])
    if error:
        return jsonify({"ok": False, "error": error}), 400
    return jsonify({"ok": True, "platform": payload["platform"], "filters": filters})


# --- PERFORMANCE MONITOR (Android, no game source needed) ---
# FPS comes from SurfaceFlinger's per-layer present timestamps (the game's
# SurfaceView, which is where Unity draws). Memory: RSS from /proc/<pid>/status
# every sample (free), PSS breakdown from dumpsys meminfo every 10 s, because
# meminfo stalls the game for about one 66 ms frame each time it runs.
PERF_SAMPLE_INTERVAL_SECONDS = 1.0
PERF_MEMINFO_EVERY_SAMPLES = 10
PERF_MAX_SAMPLES = 6 * 3600
PERF_LAYER_RESOLVE_AFTER_EMPTY = 3
# Started on a splash/app window (the game's SurfaceView did not exist yet): look again this often.
PERF_LAYER_UPGRADE_TICKS = 5
# Each session is kept as one JSON file and rewritten this often while recording, so a crash,
# an unplugged cable or closing the app loses at most this many seconds.
PERF_AUTOSAVE_SECONDS = 10
PERF_SESSION_ID_PATTERN = r"[A-Za-z0-9][A-Za-z0-9._-]{0,150}"
PERF_NO_PRESENT = 9223372036854775807
PERF_CAPTURE_COOLDOWN_SECONDS = 5.0
PERF_MAX_CAPTURES = 300
PERF_MEMINFO_FIELDS = {
    "TOTAL PSS": "total_pss",
    # Android 11 and older label the App Summary total plain "TOTAL:" (it is the PSS total).
    "TOTAL": "total_pss",
    "Java Heap": "java",
    "Native Heap": "native",
    "Graphics": "graphics",
    "Code": "code",
    "Stack": "stack",
    "Private Other": "other",
    "System": "system",
}

PERF_ANDROID_PREBUFFER_FRAMES = 6
perf_lock = threading.Lock()
perf_state = {
    "session": 0,
    "running": False,
    "device": "",
    "package": "",
    "platform": "android",
    "ios_helper": None,
    "record_id": "",
    "device_name": "",
    "ended_at": 0.0,
    "started_at": 0.0,
    "started_mono": 0.0,
    "layer": "",
    "refresh_hz": 0.0,
    "error": "",
    "samples": [],
    "capture_threshold": 0,
    "capture_dir": "",
    "captures": [],
    "capture_busy": False,
    "last_capture_mono": 0.0,
    "frames": deque(maxlen=PERF_ANDROID_PREBUFFER_FRAMES),
}


def _perf_adb_shell(device_id, command, timeout=6):
    result = subprocess.run(
        [ADB_EXECUTABLE, "-s", device_id, "shell", command],
        capture_output=True, text=True, timeout=timeout, creationflags=creation_flags,
    )
    return result.stdout or ""


def _perf_layer_names(listing):
    """Layer names from `dumpsys SurfaceFlinger --list` (old plain format and Android 14+ RequestedLayerState{...})."""
    names = []
    for raw in (listing or "").splitlines():
        line = raw.strip()
        if not line:
            continue
        match = re.match(r"^RequestedLayerState\{(.*)\}$", line)
        if match:
            line = re.sub(r"\s+(?:parentId|relativeParentId|z)=.*$", "", match.group(1))
        names.append(line)
    return names


def _perf_layer_candidates(listing, package):
    """The package's layers, best first: the SurfaceView a game draws into, then its app window."""
    skip = ("Background for", "Bounds for", "ActivityRecord", "InputSink", "animation-leash", "Task=", "WindowToken")
    surface_views, windows = [], []
    for name in _perf_layer_names(listing):
        if package not in name or any(token in name for token in skip):
            continue
        if name.startswith("SurfaceView"):
            surface_views.append(name)
        else:
            windows.append(name)
    def newest_first(name):
        # Old activities (an ad, a restart) leave stale layers behind; the newest has the highest #id.
        match = re.search(r"#(\d+)$", name)
        return -int(match.group(1)) if match else 0
    surface_views.sort(key=lambda name: (0 if "(BLAST)" in name else 1, newest_first(name)))
    windows.sort(key=newest_first)
    return surface_views + windows


def _perf_parse_latency(text):
    """(refresh period ns, present timestamps ns) from `dumpsys SurfaceFlinger --latency <layer>`."""
    lines = (text or "").strip().splitlines()
    period_ns = 0
    if lines and lines[0].strip().isdigit():
        period_ns = int(lines[0].strip())
    presents = []
    for line in lines[1:]:
        parts = line.split()
        if len(parts) != 3:
            continue
        try:
            desired, actual, _ = (int(part) for part in parts)
        except ValueError:
            continue
        present = actual if 0 < actual < PERF_NO_PRESENT else desired
        if 0 < present < PERF_NO_PRESENT:
            presents.append(present)
    return period_ns, sorted(set(presents))


def _perf_frame_stats(new_presents, previous_present, elapsed_seconds):
    """FPS, slowest frame and jank count for the frames presented since the last sample."""
    fps = round(len(new_presents) / elapsed_seconds, 1) if elapsed_seconds > 0 else 0.0
    times = ([previous_present] if previous_present else []) + list(new_presents)
    frame_ms = [(b - a) / 1e6 for a, b in zip(times, times[1:]) if b > a]
    if not frame_ms:
        return fps, 0.0, 0
    median = sorted(frame_ms)[len(frame_ms) // 2]
    jank = sum(1 for ms in frame_ms if ms > max(2 * median, 25.0))
    return fps, round(max(frame_ms), 1), jank


def _perf_slowest_gap_end(new_presents, previous_present):
    """Device-clock end (ns) of the longest gap between presents: the first frame after the freeze.

    During the freeze the screen still shows the frame before it; a game's own FPS counter only
    shows the drop from the frame after it, so that is the moment worth a screenshot.
    """
    times = ([previous_present] if previous_present else []) + list(new_presents)
    gaps = [(b - a, b) for a, b in zip(times, times[1:]) if b > a]
    return max(gaps)[1] if gaps else 0


def _perf_parse_meminfo(text):
    """App Summary from `dumpsys meminfo <pid>`, in MB."""
    memory = {}
    for line in (text or "").splitlines():
        stripped = line.strip()
        for label, key in PERF_MEMINFO_FIELDS.items():
            if stripped.startswith(label + ":"):
                match = re.match(r"^[^:]+:\s+(\d+)", stripped)
                if match:
                    memory[key] = round(int(match.group(1)) / 1024, 1)
    return memory if "total_pss" in memory else {}


def _perf_parse_proc_status_rss(text):
    """VmRSS in MB from /proc/<pid>/status."""
    match = re.search(r"^VmRSS:\s+(\d+)\s*kB", text or "", re.MULTILINE)
    return round(int(match.group(1)) / 1024, 1) if match else None


def _perf_captures_root():
    return os.path.join(_user_data_dir(), "performance_captures")


def _perf_clean_threshold(value):
    """Capture threshold in FPS: 0 means off."""
    try:
        threshold = int(float(value or 0))
    except (TypeError, ValueError):
        return None
    return threshold if 0 <= threshold <= 240 else None


def _perf_should_capture(fps, threshold, in_drop, since_last_capture, captures_taken):
    """Capture when FPS first falls to the threshold, then at most once per cooldown while it stays low."""
    if not threshold or fps is None or fps <= 0 or fps > threshold or captures_taken >= PERF_MAX_CAPTURES:
        return False
    return not in_drop or since_last_capture >= PERF_CAPTURE_COOLDOWN_SECONDS


def _perf_claim_capture(fps, now, in_drop):
    """Under perf_lock: decide whether this sample takes a low-FPS screenshot.

    Returns (capture, in_drop). A claimed capture marks the slot busy until the
    screenshot is saved or fails.
    """
    threshold = perf_state["capture_threshold"]
    capture = (not perf_state["capture_busy"]) and _perf_should_capture(
        fps, threshold, in_drop, now - perf_state["last_capture_mono"], len(perf_state["captures"]))
    if capture:
        perf_state["capture_busy"] = True
        perf_state["last_capture_mono"] = now
    return capture, bool(threshold) and 0 < fps <= threshold


def _perf_capture_filename(t, fps, slow_ms=None):
    # fps is the average over the measured second; a game's own counter shows the current frame,
    # so the slowest frame (the hitch in the picture) is named too when it is known.
    slow = f"_slow{int(round(slow_ms))}ms" if slow_ms else ""
    return f"{int(t // 60):02d}m{int(t % 60):02d}s_fps{int(round(fps))}{slow}.png"


# While low-FPS capture is on, Android keeps the last few screenshots so a drop is saved from
# around the hitch instead of after the game has recovered. PNG encoding on the phone takes
# ~1.4 s of its CPU and a raw frame is ~10 MB (up to ~2 s over USB on some phones); a raw frame
# gzipped on the phone is ~1.3 MB, about one frame every 0.8 s with no measurable extra hitches.
PERF_ANDROID_PREBUFFER_COMMAND = "screencap | gzip -1"
PERF_ANDROID_SCREENCAP_LAG_SECONDS = 0.1
# `adb shell` takes ~50-70 ms to start, so the device answered about this long after we called it.
PERF_ADB_START_SECONDS = 0.06
PERF_ANDROID_FRAME_WAIT_SECONDS = 1.3
# A raw screencap takes about a second, so a window can fall between two frames: a frame this
# close to it is still much nearer the drop than a fresh screenshot taken after the wait.
PERF_FRAME_TOLERANCE_SECONDS = 0.6
# raw screencap pixel formats: RGBA_8888, RGBX_8888, BGRA_8888 -> byte offsets of R, G, B
PERF_RAW_RGB_OFFSETS = {1: (0, 1, 2), 2: (0, 1, 2), 5: (2, 1, 0)}


def _perf_raw_to_png(raw):
    """PNG bytes for an `adb exec-out screencap` raw frame (no image library needed), or None."""
    if len(raw) < 12:
        return None
    width, height, pixel_format = struct.unpack("<III", raw[:12])
    offsets = PERF_RAW_RGB_OFFSETS.get(pixel_format)
    header = len(raw) - width * height * 4
    if not offsets or not width or not height or header not in (12, 16):
        return None
    pixels = memoryview(raw)[header:]
    row_in, row_out = width * 4, width * 3
    rows = bytearray((row_out + 1) * height)
    for y in range(height):
        rgb = bytearray(row_out)
        line = pixels[y * row_in:(y + 1) * row_in]
        rgb[0::3], rgb[1::3], rgb[2::3] = line[offsets[0]::4], line[offsets[1]::4], line[offsets[2]::4]
        start = y * (row_out + 1) + 1  # filter byte 0 stays 0
        rows[start:start + row_out] = rgb

    def chunk(kind, body):
        return struct.pack(">I", len(body)) + kind + body + struct.pack(">I", zlib.crc32(kind + body) & 0xFFFFFFFF)

    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(bytes(rows), 3)) + chunk(b"IEND", b""))


def _perf_android_prebuffer(session, device_id):
    """Keep recent raw screenshots while capture is on; frames are stamped with the host clock."""
    while _perf_is_current(session):
        with perf_lock:
            enabled = bool(perf_state["capture_threshold"])
            if not enabled:
                perf_state["frames"].clear()
        if not enabled:
            time.sleep(0.5)
            continue
        started = time.monotonic()
        try:
            # Stored compressed; decoded only for the frame that gets saved.
            raw = subprocess.run([ADB_EXECUTABLE, "-s", device_id, "exec-out", PERF_ANDROID_PREBUFFER_COMMAND],
                                 capture_output=True, timeout=10, creationflags=creation_flags).stdout or b""
        except Exception:
            raw = b""
        with perf_lock:
            if perf_state["session"] != session:
                return
            if len(raw) > 16:
                perf_state["frames"].append((started + PERF_ANDROID_SCREENCAP_LAG_SECONDS, raw))
        if len(raw) <= 16:
            time.sleep(1.0)


def _perf_pick_frame(frames, window_start, window_end, focus=None):
    """The buffered frame closest to `focus` (the hitch; default the window middle), within or just around the window."""
    target = focus if focus is not None else (window_start + window_end) / 2
    near = [frame for frame in frames
            if window_start - PERF_FRAME_TOLERANCE_SECONDS <= frame[0] <= window_end + PERF_FRAME_TOLERANCE_SECONDS]
    return min(near, key=lambda frame: abs(frame[0] - target)) if near else None


def _perf_capture_screen(session, device_id, folder, t, fps, window=None, slow_ms=None):
    """Save a device screenshot for a low-FPS moment; runs off the sampler thread.

    With `window` (host-clock start, end and optional hitch time of the measured second) the
    prebuffered frame nearest the hitch is used; otherwise, or when none was taken, a fresh `screencap -p`.
    """
    filename = _perf_capture_filename(t, fps, slow_ms)
    path = os.path.join(folder, filename)
    try:
        os.makedirs(folder, exist_ok=True)
        data, offset = b"", None
        if window:
            # A frame started inside the window may still be transferring.
            time.sleep(PERF_ANDROID_FRAME_WAIT_SECONDS)
            with perf_lock:
                frame = _perf_pick_frame(list(perf_state["frames"]), *window)
            if frame:
                try:
                    raw = frame[1]
                    if raw[:2] == b"\x1f\x8b":
                        raw = zlib.decompress(raw, 16 + zlib.MAX_WBITS)
                    data = _perf_raw_to_png(raw) or b""
                except zlib.error:
                    data = b""
                if data and len(window) > 2 and window[2] is not None:
                    offset = round(frame[0] - window[2], 2)
        if not data:
            result = subprocess.run([ADB_EXECUTABLE, "-s", device_id, "exec-out", "screencap", "-p"],
                                    capture_output=True, timeout=15, creationflags=creation_flags)
            data = result.stdout or b""
        if not data.startswith(b"\x89PNG"):
            raise RuntimeError("screencap returned no PNG")
        with open(path, "wb") as handle:
            handle.write(data)
        with perf_lock:
            if perf_state["session"] == session:
                capture = {"t": t, "fps": fps, "file": filename}
                if offset is not None:
                    capture["offset"] = offset
                perf_state["captures"].append(capture)
    except Exception as exc:
        logging.warning("Performance capture failed: %s", exc)
    finally:
        with perf_lock:
            if perf_state["session"] == session:
                perf_state["capture_busy"] = False


def _perf_foreground_package(device_id):
    text = _perf_adb_shell(device_id, "dumpsys window | grep -E 'mCurrentFocus|mFocusedApp'")
    match = re.search(r"\s([A-Za-z0-9_.]+)/[A-Za-z0-9_.$]+", text)
    return match.group(1) if match else ""


def _perf_is_current(session):
    with perf_lock:
        return perf_state["running"] and perf_state["session"] == session


def _perf_worker(session, device_id, package):
    layer, last_present, empty_ticks, tick = "", 0, 0, 0
    last_tick = time.monotonic()
    probe_in_window = False
    in_drop = False
    threading.Thread(target=_perf_android_prebuffer, args=(session, device_id), daemon=True).start()
    while _perf_is_current(session):
        tick_started = time.monotonic()
        window = (last_tick, tick_started)
        error, fps, frame_max_ms, jank, rss, memory = "", None, 0.0, 0, None, None
        hitch_at = None
        probe_window, probe_in_window = probe_in_window, False
        period_ns = 0
        try:
            upgrade = layer and not layer.startswith("SurfaceView") and tick % PERF_LAYER_UPGRADE_TICKS == 0
            if not layer or empty_ticks >= PERF_LAYER_RESOLVE_AFTER_EMPTY or upgrade:
                candidates = _perf_layer_candidates(_perf_adb_shell(device_id, "dumpsys SurfaceFlinger --list"), package)
                new_layer = candidates[0] if candidates else ""
                if new_layer != layer:
                    layer, last_present = new_layer, 0
                empty_ticks = 0
            presents = []
            read_at = time.monotonic() + PERF_ADB_START_SECONDS
            if layer:
                period_ns, presents = _perf_parse_latency(
                    _perf_adb_shell(device_id, "dumpsys SurfaceFlinger --latency " + shlex.quote(layer)))
            new_presents = [p for p in presents if p > last_present]
            if not last_present:
                # First read only sets the baseline: the buffer holds ~2 s of older frames.
                if new_presents:
                    last_present = new_presents[-1]
                else:
                    # A layer that never draws (a splash window, a closed activity) must be replaced.
                    empty_ticks += 1
            else:
                fps, frame_max_ms, jank = _perf_frame_stats(new_presents, last_present if new_presents else 0, tick_started - last_tick)
                if new_presents:
                    # Map the device clock to ours: the newest present is (within a frame) when dumpsys answered.
                    hitch_end = _perf_slowest_gap_end(new_presents, last_present)
                    hitch_at = read_at - (new_presents[-1] - hitch_end) / 1e9 if hitch_end else None
                    last_present = new_presents[-1]
                    empty_ticks = 0
                else:
                    empty_ticks += 1
            pid = _perf_adb_shell(device_id, f"pidof {shlex.quote(package)}").split()
            if pid:
                rss = _perf_parse_proc_status_rss(_perf_adb_shell(device_id, f"cat /proc/{pid[0]}/status"))
                if tick % PERF_MEMINFO_EVERY_SAMPLES == 0:
                    memory = _perf_parse_meminfo(_perf_adb_shell(device_id, f"dumpsys meminfo {pid[0]}", timeout=10))
                    probe_in_window = True
            else:
                error = "app_not_running"
            if not layer and not error:
                error = "layer_not_found"
            elif fps == 0 and not error:
                error = "game_not_drawing"
        except Exception as exc:  # adb unplugged, timeout...
            error = f"adb_error: {exc}"
        last_tick = tick_started
        with perf_lock:
            if not (perf_state["running"] and perf_state["session"] == session):
                return
            if fps is not None or rss is not None or memory:
                sample = {"t": round(tick_started - perf_state["started_mono"], 1)}
                if fps is not None:
                    sample.update({"fps": fps, "frame_max_ms": frame_max_ms, "jank": jank})
                    if probe_window:
                        # Frames slowed by our own meminfo read are not the game's jank.
                        sample["probe"] = True
                if rss is not None:
                    sample["rss"] = rss
                if memory:
                    sample["mem"] = memory
                perf_state["samples"].append(sample)
                if len(perf_state["samples"]) > PERF_MAX_SAMPLES:
                    del perf_state["samples"][: len(perf_state["samples"]) - PERF_MAX_SAMPLES]
                # A drop caused by our own meminfo read is not the game's: never capture it.
                if fps is not None and not probe_window:
                    capture, in_drop = _perf_claim_capture(fps, tick_started, in_drop)
                    if capture:
                        threading.Thread(target=_perf_capture_screen, daemon=True, args=(
                            session, device_id, perf_state["capture_dir"], sample["t"], fps,
                            (window[0], window[1], hitch_at), frame_max_ms)).start()
            perf_state["layer"] = layer
            if period_ns:
                perf_state["refresh_hz"] = round(1e9 / period_ns, 1)
            perf_state["error"] = error
        tick += 1
        time.sleep(max(0.05, PERF_SAMPLE_INTERVAL_SECONDS - (time.monotonic() - tick_started)))


# FPS, per-app memory and screenshots come from the iOS developer services:
# over plain USB below iOS 17, behind a device tunnel from iOS 17 on.
# pymobiledevice3 opens that tunnel in-process without root (--userspace, iOS
# 17.4+; iOS 17.0-17.3 only through macOS itself), so this helper runs in the
# Python that has pymobiledevice3 installed and streams one JSON event per line.
PERF_IOS_HELPER_SOURCE = r'''import sys
sys.path[:] = [p for p in sys.path if p not in ("", ".")]
import asyncio, collections, contextlib, json, os, time

from pymobiledevice3.lockdown import create_using_usbmux
from pymobiledevice3.remote.userspace_tunnel import UserspaceRsdTunnel
from pymobiledevice3.services.dvt.instruments.device_info import DeviceInfo
from pymobiledevice3.services.dvt.instruments.dvt_provider import DvtProvider
from pymobiledevice3.services.dvt.instruments.graphics import Graphics
from pymobiledevice3.services.dvt.instruments.notifications import Notifications
from pymobiledevice3.services.dvt.instruments.process_control import ProcessControl
from pymobiledevice3.services.dvt.instruments.screenshot import Screenshot
from pymobiledevice3.services.dvt.instruments.sysmontap import Sysmontap
from pymobiledevice3.services.installation_proxy import InstallationProxyService

PROC_ATTRS = ["pid", "physFootprint", "memResidentSize", "cpuUsage"]
PID_RETRY_SECONDS = 3
# While low-FPS capture is on, keep the last few screenshots so a drop can be saved
# from inside the second it was measured, not after the game has recovered.
PREBUFFER_FRAMES = 8
PREBUFFER_GAP_SECONDS = 0.2
FPS_WINDOW_SECONDS = 1.0
# iOS reports FPS for the whole display, so FPS only counts while the target app is on screen.
FOREGROUND_POLL_SECONDS = 2.0
# Old iOS reports every app's state right after subscribing.
APP_STATES_SETTLE_SECONDS = 1.0


def emit(**event):
    sys.stdout.write(json.dumps(event) + "\n")
    sys.stdout.flush()


def ios_version(lockdown):
    parts = [int(part) for part in str(lockdown.product_version).split(".")[:2]]
    return (parts + [0])[0], (parts + [0])[1]


async def mount_developer_image(lockdown):
    try:
        from pymobiledevice3.services.mobile_image_mounter import auto_mount
        await auto_mount(lockdown)
    except Exception as exc:
        if "AlreadyMounted" in type(exc).__name__:
            return
        if ios_version(lockdown) < (17, 0):
            # Nothing below works without the image on these versions.
            raise RuntimeError(f"ddi_failed: {type(exc).__name__}: {exc}") from exc
        emit(event="warning", error=f"ddi: {type(exc).__name__}: {exc}")


@contextlib.asynccontextmanager
async def developer_services(lockdown, udid):
    """The provider of the developer services for this iOS version."""
    version = ios_version(lockdown)
    if version < (17, 0):
        yield lockdown
    elif version < (17, 4):
        if sys.platform != "darwin":
            raise RuntimeError("ios_17_early_needs_mac")
        from pymobiledevice3.remote.native_tunnel import NativeRemotedTunnel
        async with NativeRemotedTunnel(serial=udid) as rsd:
            yield rsd
    else:
        async with UserspaceRsdTunnel(serial=udid) as rsd:
            yield rsd


def app_path(path):
    path = str(path or "").rstrip("/")
    return path[len("/private"):] if path.startswith("/private/") else path


async def installed_apps(lockdown):
    async with InstallationProxyService(lockdown=lockdown) as proxy:
        return await proxy.browse({"ApplicationType": "Any"}, ["CFBundleIdentifier", "CFBundleExecutable", "CFBundleName", "CFBundleDisplayName", "Path"])


def resolve_bundle(apps, target):
    """The app for a bundle id, or for the app's bundle name (CFBundleExecutable, as Package Log uses on iOS)."""
    wanted = target.strip().lower()
    for keys in (("CFBundleIdentifier",), ("CFBundleExecutable",), ("CFBundleName", "CFBundleDisplayName")):
        for app in apps:
            if any(str(app.get(key) or "").lower() == wanted for key in keys):
                return app
    return {}


class AppStates:
    """The app on screen, from app-state notifications (old iOS has no foregroundRunning in its process list).

    An app is "Running" once opened and "Suspended" a few seconds after it leaves
    the screen, so the one on screen is the last opened app that still runs.
    """

    def __init__(self):
        self.running = []

    def update(self, event):
        args = event[1] if isinstance(event, tuple) and len(event) == 2 else []
        note = args[0] if args and isinstance(args[0], dict) else {}
        path, state = app_path(note.get("execName")), note.get("state_description")
        # Sheets shown inside another app (App Store, Safari, Game Center) are not a switch of app.
        if not path or not state or path.endswith("Service.app"):
            return
        if path in self.running:
            self.running.remove(path)
        if state == "Running":
            self.running.append(path)

    def on_screen(self):
        return self.running[-1] if self.running else ""

    async def follow(self, notifications):
        async for event in notifications:
            self.update(event)


@contextlib.asynccontextmanager
async def foreground_reader(dvt, info):
    """Yields an async function giving the apps on screen as {"bundle", "path", "name"} rows."""
    if any("foregroundRunning" in p for p in await info.proclist()):
        async def read():
            return [{"bundle": p.get("bundleIdentifier") or "", "path": app_path(p.get("realAppName")), "name": p.get("name") or ""}
                    for p in await info.proclist() if p.get("isApplication") and p.get("foregroundRunning")]
        yield read
        return
    states = AppStates()
    async with Notifications(dvt) as notifications:
        follower = asyncio.create_task(states.follow(notifications))
        await asyncio.sleep(APP_STATES_SETTLE_SECONDS)

        async def read():
            if follower.done():
                raise ConnectionError("app state notifications ended")
            path = states.on_screen()
            return [{"bundle": "", "path": path, "name": ""}] if path else []
        try:
            yield read
        finally:
            follower.cancel()


async def stream(udid, target):
    lockdown = await create_using_usbmux(serial=udid, connection_type="USB")
    app = resolve_bundle(await installed_apps(lockdown), target)
    bundle, path = app.get("CFBundleIdentifier", ""), app_path(app.get("Path"))
    if not bundle:
        emit(event="error", error="app_not_installed")
        return
    await mount_developer_image(lockdown)
    emit(event="app", bundle=bundle, executable=app.get("CFBundleExecutable", ""))
    async with developer_services(lockdown, udid) as services, DvtProvider(services) as dvt, DeviceInfo(dvt) as info, \
            foreground_reader(dvt, info) as apps_on_screen:
        system_attributes = list(await info.sysmon_system_attributes())[:1]

        async def on_screen():
            return any(row["bundle"] == bundle or (path and row["path"] == path) for row in await apps_on_screen())

        emit(event="foreground", on=await on_screen())
        async with Graphics(dvt) as graphics, ProcessControl(dvt) as control, \
                Sysmontap(dvt, PROC_ATTRS, system_attributes, interval_ms=1000) as sysmon, Screenshot(dvt) as shooter:
            emit(event="ready")
            target_pid = {"pid": 0, "checked": 0.0}
            frames = collections.deque(maxlen=PREBUFFER_FRAMES)
            prebuffer = asyncio.Event()
            shot_lock = asyncio.Lock()

            async def grab():
                async with shot_lock:
                    return await shooter.get_screenshot()

            async def fps_loop():
                async for fps in graphics.fps():
                    emit(event="fps", fps=fps, at=time.monotonic())

            async def foreground_loop():
                while True:
                    await asyncio.sleep(FOREGROUND_POLL_SECONDS)
                    emit(event="foreground", on=await on_screen())

            async def memory_loop():
                async for processes in sysmon.iter_processes():
                    if not target_pid["pid"] and time.monotonic() - target_pid["checked"] >= PID_RETRY_SECONDS:
                        target_pid["checked"] = time.monotonic()
                        target_pid["pid"] = await control.process_identifier_for_bundle_identifier(bundle) or 0
                    match = next((p for p in processes if target_pid["pid"] and p.get("pid") == target_pid["pid"]), None)
                    if match is None:
                        target_pid["pid"] = 0
                        emit(event="memory", pid=0)
                    else:
                        emit(event="memory", pid=match["pid"], footprint=match.get("physFootprint") or 0,
                             resident=match.get("memResidentSize") or 0, cpu=match.get("cpuUsage"))

            async def prebuffer_loop():
                while True:
                    await prebuffer.wait()
                    started = time.monotonic()
                    try:
                        frames.append((started, await grab()))
                    except Exception as exc:
                        emit(event="warning", error=f"prebuffer: {type(exc).__name__}: {exc}")
                    await asyncio.sleep(max(0.0, PREBUFFER_GAP_SECONDS - (time.monotonic() - started)))

            async def save(at, path):
                # The FPS value covers the second before `at`: prefer a frame taken inside it.
                inside = [f for f in frames if at - FPS_WINDOW_SECONDS <= f[0] <= at]
                if inside:
                    taken, data = min(inside, key=lambda f: abs(f[0] - (at - FPS_WINDOW_SECONDS / 2)))
                else:
                    taken, data = time.monotonic(), await grab()
                with open(path, "wb") as handle:
                    handle.write(data)
                emit(event="shot", path=path, ok=True, bytes=len(data), offset=round(taken - at, 2))

            async def command_loop():
                loop = asyncio.get_running_loop()
                while True:
                    line = await loop.run_in_executor(None, sys.stdin.readline)
                    if not line:
                        return
                    parts = line.strip().split(" ", 2)
                    if parts[0] == "prebuffer" and len(parts) == 2:
                        if parts[1] == "1":
                            prebuffer.set()
                        else:
                            prebuffer.clear()
                            frames.clear()
                    elif parts[0] == "save" and len(parts) == 3:
                        try:
                            await save(float(parts[1]), parts[2])
                        except Exception as exc:
                            emit(event="shot", path=parts[2], ok=False, error=f"{type(exc).__name__}: {exc}")

            tasks = [asyncio.create_task(c) for c in (fps_loop(), foreground_loop(), memory_loop(), prebuffer_loop(), command_loop())]
            done, pending = await asyncio.wait(tasks, return_when=asyncio.FIRST_COMPLETED)
            for task in pending:
                task.cancel()
            for task in done:
                if task.exception():
                    raise task.exception()


async def foreground(udid):
    lockdown = await create_using_usbmux(serial=udid, connection_type="USB")
    await mount_developer_image(lockdown)
    async with developer_services(lockdown, udid) as services, DvtProvider(services) as dvt, DeviceInfo(dvt) as info, \
            foreground_reader(dvt, info) as apps_on_screen:
        rows = await apps_on_screen()
    rows.sort(key=lambda row: 0 if "/containers/Bundle/Application/" in row["path"] else 1)
    row = rows[0] if rows else {"bundle": "", "path": "", "name": ""}
    if row["path"] and not row["bundle"]:
        app = next((a for a in await installed_apps(lockdown) if app_path(a.get("Path")) == row["path"]), {})
        row = {"bundle": app.get("CFBundleIdentifier", ""), "name": app.get("CFBundleExecutable", "")}
    # Package Log on iOS filters by the bundle name (the executable), so report that first.
    emit(event="foreground", bundle=row["bundle"], name=row["name"])


def main():
    mode, udid = sys.argv[1], sys.argv[2]
    try:
        if mode == "stream":
            asyncio.run(stream(udid, sys.argv[3]))
        else:
            asyncio.run(asyncio.wait_for(foreground(udid), 30))
    except KeyboardInterrupt:
        pass
    except Exception as exc:
        emit(event="error", error=f"{type(exc).__name__}: {exc}")
        os._exit(1)
    os._exit(0)


main()
'''
PERF_IOS_FOREGROUND_TIMEOUT_SECONDS = 40
PERF_IOS_STOP_POLL_SECONDS = 0.5


def _perf_python_from_launcher(tool_path, head):
    """The interpreter behind a pip console-script launcher (shebang, pip's /bin/sh trampoline, or a Windows .exe)."""
    if tool_path.lower().endswith(".exe"):
        folder = os.path.dirname(tool_path)
        for candidate in (os.path.join(folder, "python.exe"), os.path.join(os.path.dirname(folder), "python.exe")):
            if os.path.exists(candidate):
                return candidate
        return ""
    lines = head.splitlines()
    if not lines or not lines[0].startswith("#!"):
        return ""
    shebang = lines[0][2:].strip()
    if shebang == "/bin/sh":
        match = re.search(r"exec'\s+(?:\"([^\"]+)\"|(\S+))", head)
        return (match.group(1) or match.group(2)) if match else ""
    parts = shebang.split()
    if parts and os.path.basename(parts[0]) == "env" and len(parts) > 1:
        return shutil.which(parts[1]) or ""
    return parts[0] if parts else ""


def _perf_launcher_python():
    """The interpreter behind an installed `pymobiledevice3` command, if any."""
    tool = (os.environ.get("EVENTINSPECTOR_PYMOBILEDEVICE3") or _resolve_ios_tool("pymobiledevice3")
            or shutil.which("pymobiledevice3") or _perf_existing(os.path.expanduser("~/.local/bin/pymobiledevice3")))
    if not tool or not os.path.exists(tool):
        return ""
    try:
        with open(tool, "rb") as handle:
            head = handle.read(1024).decode("utf-8", "ignore")
    except OSError:
        return ""
    return _perf_python_from_launcher(tool, head)


def _perf_existing(path):
    return path if path and os.path.exists(path) else ""


# Imports exactly what the helper needs (the no-root userspace tunnel came in
# pymobiledevice3 9.30), then reports the interpreter and the package version.
PERF_IOS_PROBE_CODE = (
    "import sys, importlib.metadata as m\n"
    "from pymobiledevice3.remote.userspace_tunnel import UserspaceRsdTunnel\n"
    "print(sys.executable); print(m.version('pymobiledevice3'))"
)
PERF_PYTHON_PROBE_CODE = "import sys; print(sys.executable); print('%d.%d' % sys.version_info[:2])"
PERF_IOS_TOOL_CACHE_SECONDS = 300
PERF_IOS_MIN_PYTHON = (3, 9)
_perf_ios_tool_lock = threading.Lock()
_perf_ios_tool_state = {"checked_at": 0.0, "status": None, "checking": False}


def _perf_python_candidates():
    """Interpreters that may have pymobiledevice3: the CLI's own Python first, then the usual installs.

    Skips the stubs that pop up an installer when run (macOS /usr/bin/python3
    without the Command Line Tools, the Windows Store "python" alias).
    """
    candidates = []

    def add(command):
        if command and command[0] and command not in candidates:
            if "WindowsApps" in command[0]:
                return
            if command[0] == "/usr/bin/python3" and not os.path.exists("/Library/Developer/CommandLineTools/usr/bin/python3") \
                    and not os.path.exists("/Applications/Xcode.app"):
                return
            candidates.append(command)

    add([_perf_launcher_python()])
    if sys.platform.startswith("win"):
        local = os.environ.get("LOCALAPPDATA", "")
        for exe in sorted(glob.glob(os.path.join(local, "Programs", "Python", "Python3*", "python.exe")), reverse=True):
            add([exe])
        if shutil.which("py"):
            add(["py", "-3"])
        add([shutil.which("python") or ""])
    else:
        for exe in sorted(glob.glob("/Library/Frameworks/Python.framework/Versions/3.*/bin/python3"), reverse=True):
            add([exe])
        add([shutil.which("python3") or ""])
        for exe in ("/usr/local/bin/python3", "/opt/homebrew/bin/python3", "/usr/bin/python3"):
            add([_perf_existing(exe)])
    return candidates


def _perf_install_command(python):
    """The pip command for this machine, run with the interpreter we will look in."""
    quoted = f'"{python}"' if " " in python else python
    # Homebrew's Python refuses `pip install --user` (PEP 668) unless told otherwise.
    extra = " --break-system-packages" if python.startswith(("/opt/homebrew", "/usr/local/Cellar", "/usr/local/opt")) else ""
    return f"{quoted} -m pip install --user -U{extra} pymobiledevice3"


def _perf_detect_ios_tool():
    """Find a Python with a recent enough pymobiledevice3; otherwise say what to install."""
    status = {"installed": False, "python": "", "version": "", "outdated": False, "python_found": "",
              "python_version": "", "install_command": "", "platform": "windows" if sys.platform.startswith("win") else "mac"}
    for command in _perf_python_candidates():
        try:
            probe = subprocess.run(command + ["-c", PERF_IOS_PROBE_CODE], capture_output=True, text=True,
                                   timeout=30, creationflags=creation_flags)
        except Exception:
            continue
        lines = [line.strip() for line in (probe.stdout or "").splitlines() if line.strip()]
        if probe.returncode == 0 and len(lines) >= 2:
            status.update({"installed": True, "python": lines[0], "version": lines[1]})
            return status
        error = probe.stderr or ""
        if "No module named 'pymobiledevice3." in error or "cannot import name 'UserspaceRsdTunnel'" in error:
            status["outdated"] = True
        if not status["python_found"]:
            try:
                info = subprocess.run(command + ["-c", PERF_PYTHON_PROBE_CODE], capture_output=True, text=True,
                                      timeout=15, creationflags=creation_flags)
            except Exception:
                continue
            found = [line.strip() for line in (info.stdout or "").splitlines() if line.strip()]
            if info.returncode == 0 and len(found) >= 2:
                major, minor = (int(part) for part in found[1].split(".")[:2])
                if (major, minor) >= PERF_IOS_MIN_PYTHON:
                    status.update({"python_found": found[0], "python_version": found[1]})
    if status["python_found"]:
        status["install_command"] = _perf_install_command(status["python_found"])
    return status


def _perf_ios_tool_status(refresh=False, wait=True):
    """Cached detection (it runs a few interpreters, so not on every request)."""
    with _perf_ios_tool_lock:
        cached = _perf_ios_tool_state["status"]
        fresh = cached is not None and time.time() - _perf_ios_tool_state["checked_at"] < PERF_IOS_TOOL_CACHE_SECONDS
        if fresh and not refresh:
            return cached
        if not wait:
            return cached
    status = _perf_detect_ios_tool()
    with _perf_ios_tool_lock:
        _perf_ios_tool_state.update({"checked_at": time.time(), "status": status})
    return status


def _perf_ios_python():
    status = _perf_ios_tool_status()
    return status["python"] if status and status.get("installed") else ""


# --- iOS: open a Development build so its logs are not redacted ---
# iOS replaces dynamic log values with <private>.  A Development build
# (get-task-allow) launched by the developer tools with OS_ACTIVITY_DT_MODE
# logs them in full, and the normal syslog reader then sees everything.
# TestFlight / App Store builds stay redacted whatever is done.
IOS_FULL_LOG_ENV = "OS_ACTIVITY_DT_MODE=YES"
# Launch argument: turns on Firebase Analytics DebugView for the device (no
# special build needed; Firebase keeps it on until -FIRDebugDisabled).
IOS_FULL_LOG_APP_ARGS = ("-FIRDebugEnabled",)
IOS_FULL_LOG_TIMEOUT_SECONDS = 90


def _pymobiledevice3_run(args, timeout):
    python = _perf_ios_python()
    if not python:
        raise RuntimeError("ios_tool_missing")
    return subprocess.run([python, "-m", "pymobiledevice3", *args], capture_output=True, text=True, encoding="utf-8",
                          errors="replace", timeout=timeout, creationflags=creation_flags)


def _ios_find_app(apps, search):
    """The installed app for a Package Log search text (executable, name, or bundle id)."""
    wanted = str(search or "").strip().casefold()
    if not wanted:
        return None, None
    exact, partial = [], []
    for bundle_id, info in (apps or {}).items():
        names = [bundle_id, info.get("CFBundleExecutable"), info.get("CFBundleName"), info.get("CFBundleDisplayName")]
        names = [str(n).casefold() for n in names if n]
        if wanted in names:
            exact.append((bundle_id, info))
        elif any(wanted in n for n in names):
            partial.append((bundle_id, info))
    matches = exact or partial
    return matches[0] if len(matches) == 1 else (None, [m[0] for m in matches])


def _ios_version(device_id):
    """(major, minor) iOS version of the device, None when it cannot be read."""
    try:
        read = _pymobiledevice3_run(["lockdown", "get", "--udid", device_id, "", "ProductVersion"], 30)
    except subprocess.TimeoutExpired:
        return None
    found = re.search(r'"(\d+)(?:\.(\d+))?[\d.]*"', read.stdout or "")
    return (int(found.group(1)), int(found.group(2) or 0)) if found else None


def _ios_developer_access(device_id):
    """How to reach the developer tools of this iPhone: (CLI tunnel options, error, detail).

    17.4+      the no-root --userspace tunnel (also used when the version is unknown)
    17.0-17.3  only macOS itself can open the tunnel without root
    below 17   plain USB once the Developer Disk Image is mounted (auto-mount
               succeeds when it already is, and downloads a missing image)
    """
    version = _ios_version(device_id)
    if version is None or version >= (17, 4):
        return ["--userspace"], "", ""
    if version >= (17, 0):
        return (["--native"], "", "") if sys.platform == "darwin" else ([], "ios_17_early_needs_mac", "")
    mounted = _pymobiledevice3_run(["mounter", "auto-mount", "--udid", device_id], IOS_FULL_LOG_TIMEOUT_SECONDS)
    if mounted.returncode == 0:
        return [], "", ""
    output = (mounted.stdout or "") + (mounted.stderr or "")
    # iOS 16 refuses the image while Developer Mode is off; older versions have no such switch.
    off = version >= (16, 0) and re.search(r"developer\s*mode", output, re.IGNORECASE)
    return [], "developer_mode_off" if off else "ddi_failed", output[-400:]


def _ios_launch_with_full_logs(device_id, search):
    listed = _pymobiledevice3_run(["apps", "list", "--udid", device_id, "-t", "User"], 60)
    try:
        apps = json.loads(listed.stdout or "{}")
    except ValueError:
        return {"ok": False, "error": "apps_list_failed", "detail": (listed.stderr or "")[-300:]}
    bundle_id, info = _ios_find_app(apps, search)
    if not bundle_id:
        return {"ok": False, "error": "app_ambiguous" if info else "app_not_found", "candidates": info or []}
    entitlements = info.get("Entitlements") or {}
    if entitlements.get("get-task-allow") is not True:
        return {"ok": False, "error": "not_development_build", "bundle_id": bundle_id,
                "signer": info.get("SignerIdentity") or ""}
    tunnel, error, detail = _ios_developer_access(device_id)
    if error:
        return {"ok": False, "error": error, "bundle_id": bundle_id, "detail": detail}
    launched = _pymobiledevice3_run(["developer", "dvt", "launch", "--udid", device_id, *tunnel,
                                     "--env", IOS_FULL_LOG_ENV, " ".join((bundle_id,) + IOS_FULL_LOG_APP_ARGS)],
                                    IOS_FULL_LOG_TIMEOUT_SECONDS)
    output = (launched.stdout or "") + (launched.stderr or "")
    pid = re.search(r"pid\s+(\d+)", output)
    if launched.returncode != 0 or not pid:
        return {"ok": False, "error": "launch_failed" if tunnel else "launch_failed_old_ios",
                "bundle_id": bundle_id, "detail": output[-400:]}
    return {"ok": True, "bundle_id": bundle_id, "pid": int(pid.group(1)),
            "name": info.get("CFBundleDisplayName") or info.get("CFBundleName") or bundle_id}


@app.post('/api/ios/launch-full-logs')
def ios_launch_full_logs_api():
    payload = request.get_json(silent=True) or {}
    search = str(payload.get("search") or target_package_name or "").strip()
    ios_ids = [d.get("id") for d in connected_devices_info if d.get("platform") == "ios" and d.get("id")]
    device_id = str(payload.get("device_id") or "").strip()
    if device_id and device_id not in ios_ids:
        return jsonify({"ok": False, "error": "device_not_connected"}), 400
    if not device_id:
        if len(ios_ids) != 1:
            return jsonify({"ok": False, "error": "choose_device" if ios_ids else "no_ios_device"}), 400
        device_id = ios_ids[0]
    if not search:
        return jsonify({"ok": False, "error": "search_required"}), 400
    try:
        result = _ios_launch_with_full_logs(device_id, search)
    except RuntimeError as exc:
        return jsonify({"ok": False, "error": str(exc)}), 400
    except subprocess.TimeoutExpired:
        return jsonify({"ok": False, "error": "timeout"}), 504
    result["device_id"] = device_id
    return jsonify(result), (200 if result.get("ok") else 400)


# --- Clear app data (Package Logcat "Clear data") ---
# Android: `pm clear` (same as Settings > Clear storage; it also stops the app).
# iOS: Development builds only - stop the game, then empty its data container
# (Documents, Library, tmp) over house_arrest.  Keychain items survive, as they
# do when the app is deleted and installed again.
IOS_CLEAR_DATA_HELPER_SOURCE = r'''import asyncio, json, sys
from pymobiledevice3.lockdown import create_using_usbmux
from pymobiledevice3.services.house_arrest import HouseArrestService

TOP = ("Documents", "Library", "tmp")

async def main(udid, bundle):
    lockdown = await create_using_usbmux(serial=udid, connection_type="USB")
    removed, left = 0, []
    async with await HouseArrestService.create(lockdown, bundle) as ha:
        for top in TOP:
            if await ha.exists("/" + top):
                for name in await ha.listdir("/" + top):
                    await ha.rm(f"/{top}/{name}", force=True)
                    removed += 1
        # iOS keeps a few system folders (Library/Caches, Library/Preferences); only report non-empty leftovers.
        for top in TOP:
            if await ha.exists("/" + top):
                for name in await ha.listdir("/" + top):
                    path = f"/{top}/{name}"
                    if not (await ha.isdir(path) and not await ha.listdir(path)):
                        left.append(path)
    print(json.dumps({"removed": removed, "left": left}), flush=True)

asyncio.run(main(sys.argv[1], sys.argv[2]))
'''
ANDROID_PACKAGE_RE = re.compile(r"^[A-Za-z][A-Za-z0-9_]*(\.[A-Za-z0-9_]+)+$")


def _ios_stop_app(device_id, executable):
    """Stop the game before its data is cleared: "stopped", "not_running" or "unavailable".

    "unavailable" when the developer tools cannot be reached (no Developer Disk
    Image on old iOS, Developer Mode off, iOS 17.0-17.3 from Windows).
    """
    try:
        options, error, _detail = _ios_developer_access(device_id)
    except subprocess.TimeoutExpired:
        return "unavailable"
    if error:
        return "unavailable"
    for tunnel in ([options, []] if options == ["--userspace"] else [options]):
        listed = _pymobiledevice3_run(["developer", "dvt", "proclist", "--udid", device_id, *tunnel], 60)
        try:
            processes = json.loads(listed.stdout or "")
        except ValueError:
            continue
        pids = [p.get("pid") for p in processes if isinstance(p, dict) and p.get("name") == executable and p.get("pid")]
        for pid in pids:
            _pymobiledevice3_run(["developer", "dvt", "kill", "--udid", device_id, *tunnel, str(pid)], 60)
        return "stopped" if pids else "not_running"
    return "unavailable"


def _ios_clear_app_data(device_id, search, assume_stopped=False):
    listed = _pymobiledevice3_run(["apps", "list", "--udid", device_id, "-t", "User"], 60)
    try:
        apps = json.loads(listed.stdout or "{}")
    except ValueError:
        return {"ok": False, "error": "apps_list_failed", "detail": (listed.stderr or "")[-300:]}
    bundle_id, info = _ios_find_app(apps, search)
    if not bundle_id:
        return {"ok": False, "error": "app_ambiguous" if info else "app_not_found", "candidates": info or []}
    if (info.get("Entitlements") or {}).get("get-task-allow") is not True:
        return {"ok": False, "error": "not_development_build", "bundle_id": bundle_id, "signer": info.get("SignerIdentity") or ""}
    name = info.get("CFBundleDisplayName") or info.get("CFBundleName") or bundle_id
    stopped = _ios_stop_app(device_id, info.get("CFBundleExecutable") or "")
    if stopped == "unavailable" and not assume_stopped:
        # A running game keeps its data in memory and writes it back: never clear under it.
        return {"ok": False, "error": "stop_unavailable", "bundle_id": bundle_id, "name": name}
    python = _perf_ios_python()
    result = subprocess.run([python, "-c", IOS_CLEAR_DATA_HELPER_SOURCE, device_id, bundle_id], capture_output=True,
                            text=True, encoding="utf-8", errors="replace", timeout=180, creationflags=creation_flags)
    summary = None
    for line in reversed((result.stdout or "").splitlines()):
        try:
            summary = json.loads(line)
            break
        except ValueError:
            continue
    if result.returncode != 0 or not isinstance(summary, dict):
        return {"ok": False, "error": "clear_failed", "bundle_id": bundle_id, "detail": (result.stderr or "")[-400:]}
    return {"ok": not summary.get("left"), "error": "clear_incomplete" if summary.get("left") else "",
            "bundle_id": bundle_id, "name": name, "stopped": stopped, **summary}


def _android_clear_app_data(device_id, package):
    if not ANDROID_PACKAGE_RE.match(package):
        return {"ok": False, "error": "invalid_package"}
    result = subprocess.run([ADB_EXECUTABLE, "-s", device_id, "shell", "pm", "clear", package], capture_output=True,
                            text=True, encoding="utf-8", errors="replace", timeout=60, creationflags=creation_flags)
    output = ((result.stdout or "") + (result.stderr or "")).strip()
    if "Success" in output:
        return {"ok": True, "name": package, "bundle_id": package}
    return {"ok": False, "error": "clear_failed", "detail": output[-300:]}


@app.post('/api/clear-app-data')
def clear_app_data_api():
    payload = request.get_json(silent=True) or {}
    platform = "ios" if active_platform == "ios" else "android"
    search = str(payload.get("search") or "").strip()
    ids = [d.get("id") for d in connected_devices_info if d.get("platform") == platform and d.get("id")]
    device_id = str(payload.get("device_id") or "").strip()
    if device_id and device_id not in ids:
        return jsonify({"ok": False, "error": "device_not_connected"}), 400
    if not device_id:
        if len(ids) != 1:
            return jsonify({"ok": False, "error": "choose_device" if ids else "no_device"}), 400
        device_id = ids[0]
    if not search:
        return jsonify({"ok": False, "error": "search_required"}), 400
    try:
        result = (_ios_clear_app_data(device_id, search, assume_stopped=payload.get("assume_stopped") is True)
                  if platform == "ios" else _android_clear_app_data(device_id, search))
    except RuntimeError as exc:
        return jsonify({"ok": False, "error": str(exc)}), 400
    except subprocess.TimeoutExpired:
        return jsonify({"ok": False, "error": "timeout"}), 504
    result.update({"device_id": device_id, "platform": platform})
    logging.info("Clear app data %s on %s (%s): %s", search, device_id, platform, result.get("error") or "ok")
    return jsonify(result), (200 if result.get("ok") else 400)


@app.get('/api/perf/ios-tool')
def perf_ios_tool_api():
    refresh = request.args.get("refresh") == "1"
    return jsonify({"ok": True, **_perf_ios_tool_status(refresh=refresh)})


def _perf_ios_foreground_package(device_id):
    python = _perf_ios_python()
    if not python:
        raise RuntimeError("ios_tool_missing")
    result = subprocess.run([python, "-c", PERF_IOS_HELPER_SOURCE, "foreground", device_id], capture_output=True, text=True,
                            timeout=PERF_IOS_FOREGROUND_TIMEOUT_SECONDS, creationflags=creation_flags)
    for line in reversed((result.stdout or "").splitlines()):
        try:
            event = json.loads(line)
        except ValueError:
            continue
        if event.get("event") == "foreground":
            return event.get("name") or event.get("bundle") or ""
        if event.get("event") == "error":
            raise RuntimeError(event.get("error") or "ios_error")
    raise RuntimeError("ios_helper_no_output")


def _perf_mb(value):
    return round((value or 0) / 1048576, 1)


def _perf_stop_ios_helper(session, proc):
    """Stop the helper once this session ends (Stop, new Start) so the reader loop returns."""
    while proc.poll() is None and _perf_is_current(session):
        time.sleep(PERF_IOS_STOP_POLL_SECONDS)
    if proc.poll() is None:
        try:
            proc.stdin.close()
        except Exception:
            pass
        proc.terminate()
        try:
            proc.wait(timeout=3)
        except subprocess.TimeoutExpired:
            proc.kill()


def _perf_ios_send(proc, command):
    """Under perf_lock: one command line to the iOS helper; a closed pipe just means it already stopped."""
    try:
        proc.stdin.write(command + "\n")
        proc.stdin.flush()
        return True
    except Exception:
        return False


def _perf_ios_apply_event(session, proc, event, now, status):
    """Fold one helper event into perf_state; `status` keeps the latest memory and drop state across events."""
    kind = event.get("event")
    with perf_lock:
        if not (perf_state["running"] and perf_state["session"] == session):
            return
        if kind == "ready":
            perf_state["error"] = ""
            # Keep recent screenshots only while low-FPS capture is on.
            _perf_ios_send(proc, f"prebuffer {1 if perf_state['capture_threshold'] else 0}")
        elif kind == "memory":
            if event.get("pid"):
                status["memory"] = {"footprint": _perf_mb(event.get("footprint")), "resident": _perf_mb(event.get("resident"))}
                if perf_state["error"] == "app_not_running":
                    perf_state["error"] = ""
            else:
                status["memory"] = None
                perf_state["error"] = "app_not_running"
        elif kind == "foreground":
            status["on_screen"] = bool(event.get("on"))
            if not status["on_screen"] and perf_state["error"] in ("", "app_not_on_screen"):
                perf_state["error"] = "app_not_on_screen"
            elif status["on_screen"] and perf_state["error"] == "app_not_on_screen":
                perf_state["error"] = ""
        elif kind == "fps" and status.get("on_screen") is False:
            # Display FPS while another app is on screen is not this game's: keep memory only.
            status["in_drop"] = False
            if status["memory"]:
                perf_state["samples"].append({"t": round(now - perf_state["started_mono"], 1), "mem": dict(status["memory"])})
        elif kind == "fps":
            fps = float(event.get("fps") or 0)
            sample = {"t": round(now - perf_state["started_mono"], 1), "fps": fps}
            if status["memory"]:
                sample["mem"] = dict(status["memory"])
            perf_state["samples"].append(sample)
            if len(perf_state["samples"]) > PERF_MAX_SAMPLES:
                del perf_state["samples"][: len(perf_state["samples"]) - PERF_MAX_SAMPLES]
            capture, status["in_drop"] = _perf_claim_capture(fps, now, status["in_drop"])
            if capture:
                filename = _perf_capture_filename(sample["t"], fps)
                target = os.path.join(perf_state["capture_dir"], filename)
                try:
                    os.makedirs(perf_state["capture_dir"], exist_ok=True)
                    # `at` is the helper's clock when this FPS second ended: it saves a frame from inside that second.
                    if not _perf_ios_send(proc, f"save {event.get('at', 0)} {target}"):
                        raise RuntimeError("iOS helper stopped")
                    status["pending"][target] = {"t": sample["t"], "fps": fps, "file": filename}
                except Exception as exc:
                    logging.warning("Performance capture failed: %s", exc)
                    perf_state["capture_busy"] = False
        elif kind == "shot":
            capture = status["pending"].pop(event.get("path"), None)
            if capture and event.get("ok"):
                perf_state["captures"].append(capture)
            elif capture:
                logging.warning("Performance capture failed: %s", event.get("error"))
            perf_state["capture_busy"] = False
        elif kind == "error":
            perf_state["error"] = f"ios_error: {event.get('error')}"


def _perf_ios_worker(session, device_id, package):
    python = _perf_ios_python()
    if not python:
        with perf_lock:
            if perf_state["session"] == session:
                perf_state["error"] = "ios_tool_missing"
        return
    with perf_lock:
        perf_state["error"] = "ios_connecting"
    try:
        proc = subprocess.Popen([python, "-c", PERF_IOS_HELPER_SOURCE, "stream", device_id, package],
                                stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL,
                                text=True, bufsize=1, creationflags=creation_flags)
    except Exception as exc:
        with perf_lock:
            if perf_state["session"] == session:
                perf_state["error"] = f"ios_error: {exc}"
        return
    with perf_lock:
        if perf_state["session"] == session:
            perf_state["ios_helper"] = proc
    threading.Thread(target=_perf_stop_ios_helper, args=(session, proc), daemon=True).start()
    status = {"memory": None, "in_drop": False, "pending": {}, "on_screen": None}
    for line in proc.stdout:
        try:
            event = json.loads(line)
        except ValueError:
            continue
        _perf_ios_apply_event(session, proc, event, time.monotonic(), status)
    proc.wait()
    with perf_lock:
        if perf_state["ios_helper"] is proc:
            perf_state["ios_helper"] = None
        if perf_state["running"] and perf_state["session"] == session:
            perf_state["capture_busy"] = False
            if not perf_state["error"].startswith("ios_error"):
                perf_state["error"] = "ios_disconnected"


def _perf_devices():
    """Devices of the active platform; discovery already keeps them USB-only."""
    with lock:
        devices = list(connected_devices_info)
    return [
        {"id": d.get("id", ""), "name": d.get("name") or d.get("id", ""), "platform": d.get("platform", "android")}
        for d in devices if d.get("id")
    ]


def _perf_device_platform(device_id):
    return next((d["platform"] for d in _perf_devices() if d["id"] == device_id), "android")


@app.get('/api/perf/devices')
def perf_devices_api():
    return jsonify({"ok": True, "platform": active_platform, "devices": _perf_devices()})


@app.get('/api/perf/foreground')
def perf_foreground_api():
    device_id = (request.args.get("device") or "").strip()
    if not device_id:
        return jsonify({"ok": False, "error": "missing_device"}), 400
    try:
        if _perf_device_platform(device_id) == "ios":
            package = _perf_ios_foreground_package(device_id)
        else:
            package = _perf_foreground_package(device_id)
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 502
    return jsonify({"ok": True, "package": package})


@app.post('/api/perf/start')
def perf_start_api():
    payload = request.get_json(silent=True) or {}
    device_id = str(payload.get("device") or "").strip()
    package = str(payload.get("package") or "").strip()
    platform = _perf_device_platform(device_id)
    # Android: a package name. iOS: the bundle name Package Log uses (e.g. PixelArt, may contain
    # spaces) or a bundle id (may contain hyphens).
    package_pattern = r"[A-Za-z0-9][A-Za-z0-9 ._-]{0,99}" if platform == "ios" else r"[A-Za-z0-9_]+(\.[A-Za-z0-9_]+)+"
    if not device_id or not re.fullmatch(package_pattern, package):
        return jsonify({"ok": False, "error": "invalid_device_or_package"}), 400
    threshold = _perf_clean_threshold(payload.get("capture_threshold"))
    if threshold is None:
        return jsonify({"ok": False, "error": "invalid_capture_threshold"}), 400
    _perf_finish_session()
    record_id = f"{_perf_capture_folder_name(package)}_{time.strftime('%Y%m%d_%H%M%S')}"
    capture_dir = os.path.join(_perf_captures_root(), record_id)
    device_name = next((d["name"] for d in _perf_devices() if d["id"] == device_id), device_id)
    with perf_lock:
        perf_state.update({
            "record_id": record_id, "device_name": device_name, "ended_at": 0.0,
            "session": perf_state["session"] + 1, "running": True, "device": device_id, "package": package, "platform": platform, "ios_helper": None,
            "started_at": time.time(), "started_mono": time.monotonic(), "layer": "", "refresh_hz": 0.0, "error": "", "samples": [],
            "capture_threshold": threshold, "capture_dir": capture_dir, "captures": [], "capture_busy": False, "last_capture_mono": 0.0,
            "frames": deque(maxlen=PERF_ANDROID_PREBUFFER_FRAMES),
        })
        session = perf_state["session"]
    worker = _perf_ios_worker if platform == "ios" else _perf_worker
    threading.Thread(target=worker, args=(session, device_id, package), daemon=True).start()
    threading.Thread(target=_perf_autosave, args=(session,), daemon=True).start()
    return jsonify({"ok": True, "session": session})


@app.post('/api/perf/capture-threshold')
def perf_capture_threshold_api():
    threshold = _perf_clean_threshold((request.get_json(silent=True) or {}).get("threshold"))
    if threshold is None:
        return jsonify({"ok": False, "error": "invalid_capture_threshold"}), 400
    with perf_lock:
        perf_state["capture_threshold"] = threshold
        helper = perf_state["ios_helper"] if perf_state["running"] and perf_state["platform"] == "ios" else None
        if helper is not None and helper.poll() is None:
            _perf_ios_send(helper, f"prebuffer {1 if threshold else 0}")
    return jsonify({"ok": True, "threshold": threshold})


def _perf_capture_folder_name(package):
    return re.sub(r"[^A-Za-z0-9._-]+", "_", package)


def _perf_project_capture_folders(package):
    """Session folders (<project>_YYYYmmdd_HHMMSS) of exactly this project under the captures root."""
    root = _perf_captures_root()
    pattern = re.compile(re.escape(_perf_capture_folder_name(package)) + r"_\d{8}_\d{6}")
    try:
        names = os.listdir(root)
    except OSError:
        return []
    return [os.path.join(root, name) for name in sorted(names)
            if pattern.fullmatch(name) and os.path.isdir(os.path.join(root, name)) and not os.path.islink(os.path.join(root, name))]


def _perf_capture_summary(folders):
    files, size = 0, 0
    for folder in folders:
        for name in os.listdir(folder):
            if name.lower().endswith(".png"):
                files += 1
                size += os.path.getsize(os.path.join(folder, name))
    return {"folders": len(folders), "files": files, "bytes": size}


def _perf_clean_project(value):
    project = str(value or "").strip()
    return project if re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9 ._-]{0,99}", project) else ""


def _perf_sessions_root():
    return os.path.join(_user_data_dir(), "performance_sessions")


def _perf_session_summary(record):
    """Headline numbers of a saved session, computed the same way as the tiles."""
    samples = record.get("samples") or []
    fps = sorted(s["fps"] for s in samples if s.get("fps") and not s.get("probe"))
    mem_key = "footprint" if record.get("platform") == "ios" else "total_pss"
    memory = [s["mem"][mem_key] for s in samples if (s.get("mem") or {}).get(mem_key)]
    return {
        "id": record.get("id", ""),
        "package": record.get("package", ""),
        "platform": record.get("platform", "android"),
        "device": record.get("device", ""),
        "device_name": record.get("device_name", ""),
        "started_at": record.get("started_at", 0),
        "ended_at": record.get("ended_at", 0),
        "complete": bool(record.get("ended_at")),
        "duration": max([s.get("t", 0) for s in samples] or [0]),
        "avg_fps": round(sum(fps) / len(fps), 1) if fps else None,
        "low_fps": fps[min(len(fps) - 1, int(0.05 * len(fps)))] if fps else None,
        "jank": sum(s.get("jank") or 0 for s in samples if not s.get("probe")) if record.get("platform") != "ios" else None,
        "peak_memory": max(memory) if memory else None,
        "memory_key": mem_key,
        "captures": len(record.get("captures") or []),
    }


def _perf_save_session(session=None):
    """Write the current (or given) session to performance_sessions/<id>.json atomically."""
    with perf_lock:
        if not perf_state["record_id"] or (session is not None and perf_state["session"] != session) or not perf_state["samples"]:
            return ""
        record = {
            "version": 1,
            "id": perf_state["record_id"],
            "package": perf_state["package"],
            "platform": perf_state["platform"],
            "device": perf_state["device"],
            "device_name": perf_state["device_name"],
            "started_at": perf_state["started_at"],
            "ended_at": perf_state["ended_at"],
            "refresh_hz": perf_state["refresh_hz"],
            "layer": perf_state["layer"],
            "capture_threshold": perf_state["capture_threshold"],
            "capture_dir": perf_state["capture_dir"],
            "captures": list(perf_state["captures"]),
            "samples": list(perf_state["samples"]),
        }
    record["summary"] = _perf_session_summary(record)
    folder = _perf_sessions_root()
    os.makedirs(folder, exist_ok=True)
    target = os.path.join(folder, f"{record['id']}.json")
    temp = target + ".tmp"
    with open(temp, "w", encoding="utf-8") as handle:
        json.dump(record, handle, separators=(",", ":"))
    os.replace(temp, target)
    return target


def _perf_autosave(session):
    while _perf_is_current(session):
        time.sleep(PERF_AUTOSAVE_SECONDS)
        if _perf_is_current(session):
            try:
                _perf_save_session(session)
            except Exception as exc:
                logging.warning("Performance autosave failed: %s", exc)


def _perf_finish_session():
    """Stop the current session and write its final file."""
    with perf_lock:
        was_running = perf_state["running"]
        perf_state["running"] = False
        if was_running:
            perf_state["ended_at"] = time.time()
    if was_running:
        try:
            _perf_save_session()
        except Exception as exc:
            logging.warning("Performance session save failed: %s", exc)


def _perf_session_file(session_id):
    session_id = str(session_id or "")
    if not re.fullmatch(PERF_SESSION_ID_PATTERN, session_id):
        return ""
    path = os.path.join(_perf_sessions_root(), f"{session_id}.json")
    return path if os.path.isfile(path) else ""


_perf_summary_cache = {}


def _perf_warm_ios_tool_status():
    try:
        _perf_ios_tool_status()
    except Exception as exc:
        logging.warning("pymobiledevice3 detection failed: %s", exc)


threading.Thread(target=_perf_warm_ios_tool_status, daemon=True).start()


@app.get('/api/perf/sessions')
def perf_sessions_api():
    folder = _perf_sessions_root()
    try:
        names = [name for name in os.listdir(folder) if name.endswith(".json")]
    except OSError:
        names = []
    sessions = []
    for name in names:
        path = os.path.join(folder, name)
        try:
            mtime = os.path.getmtime(path)
            cached = _perf_summary_cache.get(path)
            if not cached or cached[0] != mtime:
                with open(path, encoding="utf-8") as handle:
                    record = json.load(handle)
                cached = (mtime, record.get("summary") or _perf_session_summary(record))
                _perf_summary_cache[path] = cached
            sessions.append(cached[1])
        except (OSError, ValueError):
            continue
    with perf_lock:
        live = perf_state["record_id"] if perf_state["running"] else ""
    for item in sessions:
        item["recording"] = item.get("id") == live
    sessions.sort(key=lambda item: item.get("started_at") or 0, reverse=True)
    return jsonify({"ok": True, "folder": folder, "sessions": sessions})


@app.get('/api/perf/sessions/<session_id>')
def perf_session_api(session_id):
    path = _perf_session_file(session_id)
    if not path:
        return jsonify({"ok": False, "error": "not_found"}), 404
    with open(path, encoding="utf-8") as handle:
        record = json.load(handle)
    return jsonify({"ok": True, "session": record})


@app.post('/api/perf/sessions/delete')
def perf_session_delete_api():
    """Delete a saved session file; its screenshots stay (Clear captures removes those)."""
    session_id = str((request.get_json(silent=True) or {}).get("id") or "")
    path = _perf_session_file(session_id)
    if not path:
        return jsonify({"ok": False, "error": "not_found"}), 404
    with perf_lock:
        if perf_state["running"] and perf_state["record_id"] == session_id:
            return jsonify({"ok": False, "error": "recording"}), 409
    os.remove(path)
    _perf_summary_cache.pop(path, None)
    return jsonify({"ok": True})


@app.get('/api/perf/captures-summary')
def perf_captures_summary_api():
    project = _perf_clean_project(request.args.get("package"))
    if not project:
        return jsonify({"ok": False, "error": "invalid_package"}), 400
    return jsonify({"ok": True, "package": project, **_perf_capture_summary(_perf_project_capture_folders(project))})


@app.post('/api/perf/clear-captures')
def perf_clear_captures_api():
    """Delete the low-FPS screenshots of one project (all its sessions); never while it is recording."""
    project = _perf_clean_project((request.get_json(silent=True) or {}).get("package"))
    if not project:
        return jsonify({"ok": False, "error": "invalid_package"}), 400
    with perf_lock:
        if perf_state["running"] and _perf_capture_folder_name(perf_state["package"]) == _perf_capture_folder_name(project):
            return jsonify({"ok": False, "error": "recording"}), 409
    folders = _perf_project_capture_folders(project)
    summary = _perf_capture_summary(folders)
    root = os.path.realpath(_perf_captures_root())
    for folder in folders:
        if os.path.dirname(os.path.realpath(folder)) == root:
            shutil.rmtree(folder)
    with perf_lock:
        if not perf_state["running"] and perf_state["capture_dir"] in folders:
            perf_state["captures"] = []
    return jsonify({"ok": True, "package": project, **summary})


@app.post('/api/perf/open-captures')
def perf_open_captures_api():
    saved = str((request.get_json(silent=True) or {}).get("session") or "")
    with perf_lock:
        folder = perf_state["capture_dir"] if perf_state["captures"] else ""
    if saved and re.fullmatch(PERF_SESSION_ID_PATTERN, saved) and os.path.isdir(os.path.join(_perf_captures_root(), saved)):
        folder = os.path.join(_perf_captures_root(), saved)
    folder = folder or _perf_captures_root()
    try:
        os.makedirs(folder, exist_ok=True)
        if sys.platform == 'darwin':
            subprocess.Popen(['open', folder])
        elif sys.platform.startswith('win'):
            os.startfile(folder)
        else:
            subprocess.Popen(['xdg-open', folder])
        return jsonify({"ok": True, "folder": folder})
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 400


@app.post('/api/perf/stop')
def perf_stop_api():
    _perf_finish_session()
    with perf_lock:
        record_id = perf_state["record_id"]
    return jsonify({"ok": True, "saved": record_id if _perf_session_file(record_id) else ""})


@app.get('/api/perf/status')
def perf_status_api():
    try:
        since = max(0, int(request.args.get("since", 0)))
    except ValueError:
        since = 0
    with perf_lock:
        samples = perf_state["samples"]
        if since > len(samples):
            since = 0
        return jsonify({
            "ok": True,
            "session": perf_state["session"],
            "running": perf_state["running"],
            "device": perf_state["device"],
            "package": perf_state["package"],
            "platform": perf_state["platform"],
            "record_id": perf_state["record_id"],
            "started_at": perf_state["started_at"],
            "layer": perf_state["layer"],
            "refresh_hz": perf_state["refresh_hz"],
            "error": perf_state["error"],
            "total": len(samples),
            "from": since,
            "samples": samples[since:],
            "capture_threshold": perf_state["capture_threshold"],
            "capture_dir": perf_state["capture_dir"],
            "captures": list(perf_state["captures"]),
        })


# --- CLIPBOARD (desktop app) ---
# The Windows app renders with Qt WebEngine, which blocks page JavaScript from
# writing the clipboard (both navigator.clipboard and execCommand('copy')).
# The local server runs on the same computer, so Copy buttons fall back to it.
CLIPBOARD_MAX_CHARS = 100000


def _set_windows_clipboard(text):
    import ctypes
    from ctypes import wintypes
    cf_unicodetext, gmem_moveable = 13, 0x0002
    user32 = ctypes.WinDLL("user32", use_last_error=True)
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    user32.OpenClipboard.argtypes = [wintypes.HWND]
    user32.OpenClipboard.restype = wintypes.BOOL
    user32.EmptyClipboard.restype = wintypes.BOOL
    user32.SetClipboardData.argtypes = [wintypes.UINT, wintypes.HANDLE]
    user32.SetClipboardData.restype = wintypes.HANDLE
    user32.CloseClipboard.restype = wintypes.BOOL
    kernel32.GlobalAlloc.argtypes = [wintypes.UINT, ctypes.c_size_t]
    kernel32.GlobalAlloc.restype = wintypes.HGLOBAL
    kernel32.GlobalLock.argtypes = [wintypes.HGLOBAL]
    kernel32.GlobalLock.restype = wintypes.LPVOID
    kernel32.GlobalUnlock.argtypes = [wintypes.HGLOBAL]
    kernel32.GlobalFree.argtypes = [wintypes.HGLOBAL]
    data = text.encode("utf-16-le") + b"\x00\x00"
    for _ in range(20):  # another app may hold the clipboard for a moment
        if user32.OpenClipboard(None):
            break
        time.sleep(0.05)
    else:
        raise RuntimeError("clipboard is busy")
    try:
        user32.EmptyClipboard()
        handle = kernel32.GlobalAlloc(gmem_moveable, len(data))
        if not handle:
            raise ctypes.WinError(ctypes.get_last_error())
        pointer = kernel32.GlobalLock(handle)
        ctypes.memmove(pointer, data, len(data))
        kernel32.GlobalUnlock(handle)
        if not user32.SetClipboardData(cf_unicodetext, handle):
            kernel32.GlobalFree(handle)
            raise ctypes.WinError(ctypes.get_last_error())
    finally:
        user32.CloseClipboard()


def _set_system_clipboard(text):
    if sys.platform.startswith("win"):
        try:
            _set_windows_clipboard(text)
            return
        except Exception as exc:
            logging.warning("Win32 clipboard failed, using clip.exe: %s", exc)
            # clip.exe reads UTF-16LE when the input starts with a byte-order mark.
            subprocess.run(["clip"], input=b"\xff\xfe" + text.encode("utf-16-le"), check=True, timeout=10,
                           creationflags=creation_flags)
            return
    if sys.platform == "darwin":
        subprocess.run(["pbcopy"], input=text.encode("utf-8"), check=True, timeout=10,
                       env={**os.environ, "LANG": "en_US.UTF-8"})
        return
    for command in (["wl-copy"], ["xclip", "-selection", "clipboard"], ["xsel", "--clipboard", "--input"]):
        if shutil.which(command[0]):
            subprocess.run(command, input=text.encode("utf-8"), check=True, timeout=10)
            return
    raise RuntimeError("no clipboard tool")


@app.post('/api/clipboard')
def clipboard_api():
    # Only the app's own window (same computer) may set this computer's clipboard.
    if request.remote_addr not in ("127.0.0.1", "::1"):
        return jsonify({"ok": False, "error": "local_only"}), 403
    text = str((request.get_json(silent=True) or {}).get("text") or "")
    if not text or len(text) > CLIPBOARD_MAX_CHARS:
        return jsonify({"ok": False, "error": "invalid_text"}), 400
    try:
        _set_system_clipboard(text)
    except Exception as exc:
        logging.warning("Clipboard copy failed: %s", exc)
        return jsonify({"ok": False, "error": "clipboard_failed"}), 500
    return jsonify({"ok": True})


# INDIEZ logo shown in the footer, embedded so it ships inside the remote-update payload
INDIEZ_LOGO_DATA_URI = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAUcAAABSCAYAAADHJRb3AAAdk0lEQVR42u2de1hU1733v2vPjRkYGK7DHUEFlCDKeIlGTYh3iBrr0ZijpzFtGm1jLPGtJk2Pnpya9iRpq4mJPo3v07w2jR6rTRMbxURJlHhHkKsGoyAiiKDMDLdhLnvv9f6BGqMDzJ4ZLpr1eR6fBJhZs/Zas7/7t9b6XQilFAwGg8H4PhwbAgaDwWDiyGAwGEwcGQwG44ETx8bGxqlsP5TBYDBxvItt27YdPHv27GE2RQwGg4njTWpra5/fsmUL/vznPz/KpojBYDBxvMmHH374/uXLl7F7925UVFTsYtPEYDD6GjJQ9vUopcjPz6d79+7F3/72N1y+fBkAMHPmTMyfPx9ZWVkLIyIidrMpYzAYPxhxtFgseP3112lubi4uXLgAs9n8nWnLcYiJiUFSUhJ++ctfIjMzk7BpYzAYvY18IHRCqVRi9uzZsFqtqK+v/544AkBsbCzmzJmD1NTUFWzKGAzGD2pZLYoirl+/PuvKlSvbs7OzA48dOwYAeOuttzBnzpztUVFRy/z8/NrZlDEYjB+UON7Jp59+SufNm4ekpCTk5+fr/f39G9lUMRiM+2ZZTR3XqWg5B4BAFjDZa3uBM2fOJGPGjKHPPPMMmDAyGIz7xnKkjiYDX/9Bgdh2ElS0gdOkQJnwplcPSnJzc+m4ceOCtFqtiU0Tg8EY8JajaL1M7dW/AbVfAyh/65de71hGRgaRyWRshhgMxsAXRypYYL/0Kqi9rtc7xoSRwWDgfomQEW7spn0hjLecwhkMBuM+EEcKwbi/zzp28uRJarPZ2AwxGIwBKo6UB0QLRPs1Ktob+qRTdrsdq1evxo4dO5j5yGAwMLD2HKkAypseFi0VJ8S2ElD7FQB9o1V5eXn0+PHjaGlpwVNPPQWNRsNmisFgDABxFO0Q20qpo+EDdPox9h02mw1//OMfQSlFWVkZ/vWvf9FFixaxeGoGg9Hfy2oKseUUtdf8d58LI9C515ibm3v757fffhvt7e0KNlUMBqNfxZHar1FH3SZQobXPO9PR0YENGzZAFMXbv8vPz8eBAwfs7PSawWD067Kab/oMIn+9TzvR1tbme/HixYKCgoLkzz///B6Xnj/84Q/QaDQ0MTFxfWxs7DrmA8lgMNDX4YO2iqVUtFVLakTmmwblkHck7ws2NTUZzp07V3D69Gns3bsXR48ehcPhcPrasLAwZGZmYvr06UhNTc1LTEx8TKlUshlkMBh9I4726nUUoh2uO2tbAcECVeJWl8XRaDSmnjhxovT48eP4/PPPUVxc/L2ldHdotVo8/vjjmD59OkaPHm0fPXq0iuNYhVkGg9HLy2pFxPOQ5hieA75pL6jDmEoUQWWuvMtqtaYeOnQIO3fuRF2dtIib1tZW5OTkoL6+Hv7+/kqDwcBmkcFgDKx8jmJ7OXXU/A6ivR7KmDWQBblWwoBSivPnz+86cuTIgmPHjuHEiRO4cOFCjyGDGo0GBoMBEyZMwMSJE/HII48kBwYGnmfTyGAwBo448uYE++XXK4W2AgAA5zsCqsEbCIhcchnWEydOvH/8+HEcOnQIJSUlTkUxIyMDkyZNwvjx4zF69GjCHMMZDMaAFEf+2l+po+GvAG7uFRIFVAl/Auc3wi2HbaPRmJqfn1+6dOlSNDR8P0zx6aefxpo1aypSUlKGKRTM5ZHBYAxQcRQ7Kqm9ag0o3/S938sDJkMR9xoBcf+AJDs7m77zzju3f/b19UVeXl6DwWAI7+3BoIIF1HKOim0lkOkyQNQJD0RkTmNj49TDhw8fNBqNbmU7kslkGDduXGlqamoax3EwGo2pX375ZWlTU5Ok9gghCAgIwJQpU6aFhYXlwrU95sAvv/zSWF9f79Jn6HQ6TJs2bXxISMhJURRRVVX17pEjR1ZYrd7JOUoIAcdx8PHxgb+/PzQaDfz8/BAUFLQ7KChoa0BAQK5KpXKpLYfDgaKiIltxcbFSEAS3+hMSEoJp06YN1ul0VQ6HA8XFxa0lJSV+lFJwHAdCyO0+3/3/d/6uq5/vvGZnf3PlvxzHIT4+fmF4ePhuQjpvKZPJlHTw4MGKpqam/hVAQpCQkIBJkyYRtVrteZkE/vque4QRAITWAnBtRVSmNbgtKj//+c+3f/jhh4tNps4E4FlZWUhLS+tFYaSg1stUaD0D0VIOaqvt/Oe4AUXsyw/EEzAkJCQ3JSUl980335x67px7UU8JCQkjbgmhTqcrGz58uNvtXbt27eCzzz47WKfTVbkgINHFxcXYu3evS22PGzcOkydPTgZwkuM4xMXFvVhdXb3ilVde6e1hXnDzHxYuXIgJEyYgLi5uRURExGa53PltplAoMGzYsPDy8nLj1q1b3frQqVOn4tFHH00AUKVQKJCcnBxbVlZm3LJly4D5/o0ZMwavvvpq2C1hBAC1Wn2+o6MDf/nLX/q1b7GxsXjttdcKnT3QJJt41HKRis1Hnf9NtIBv/BuoYHG7s0OHDl2ycOFCAJ0lW1966SV09eXyzEpsVwgtR6ijdiO11/4R/PUdEMyHIXZ8CypaILQcAbVWPRBhORzHYdiwYdNWrlxpio2N9Vp7v/rVrwqHDh0q+f3bt2/Hnj17Ki0WS69fu0KhwKRJk8i6dev6bLx37dqF7OxszJs3772tW7fShoaGWV1Z2Fqt1vSjH/1o8I9//GO4W7XTm+31Bunp6QgODt6Mu8oxp6amXgkLC+vXvs2ePRtDhgwZ7cwdULI48sZ9oGJ7NyfYZyHc+IR6cuOtXLkyx8/PD5mZmUhPTyfetBJFywXKN3xIHdXr7I6r70MwfQGxvRzUceO7/VMAVGgD37QfDwocx2HkyJFBv/jFL7zW3kMPPTR69erVVxISEiS//91338VXX31F7XZ7r1+7SqXClClTlMuXL+/zcf/ggw+wevXqnKKiohqe57vaCqh66qmnMmfOnOnWPHizPW8TFBSEtLQ0u4+Pzz39jomJWTJy5Mh+69uoUaPw2GOPre/qcJeTZm21+QrNh3uqvgX+xj8gtpe6LZBJSUlZCxcuxKpVq+CNKBgqtCsEUy51VP+WOq78Dvz1jyG0nelcPotdJ9QVmr8C7YX6OP2FXC6HwWBInj9/vtcEMi0tLTY7OxvuWACbNm1Cfn4+7W6/jRDiFfX09fV1PP7442+mpaX1+bifO3cO2dnZMd09DEJDQ/dnZmZ6LT2ft9tzl7S0NAwaNCjLmYgHBAR8nZ6e3m99mzNnDqKiotZ5pUyC2JrfRnmzC/lxTXDUvQNqb6Tu1o957bXXVowdO9Yjq1G0fEsd9f+X2iuz7Y76P4NvOQrRWg0qNLuUm5I6jBBb8x+ojBcBAQHnp0yZYg8KCoK3av2kp6eTJUuWwA0PBWzevBlnz54t6CpCilLqtRjR6OjoV2bNmtUv426xWLB582aUlpYanV0rx3FISUmJmT17ttceXN5sDx7sN+p0utxu9lxzvbHVA+nlnzFu3Lhp3Rlf0mrImI+4nPBW7LgER+1boEKHu1/kza6e+t194iyYDlB71SvUXv0b8Dc+gdhxsXPZTB2Sl+GC6TAeqDRMHIdBgwZlSY0s6u5U2sfHB4899tjijIwMyf25cOEC3n//fUN1dfUbvZ15SaFQYPjw4TnubAN4g7q6Ouzbty/QaDQ+7Ozvfn5+taNGjfJoz9HT9uDlw47hw4fndeV+RwhBZGTkir6OctNoNMjMzERISEiud2rIUB5ia4GUaYPQVgS+5n8kxWrfOXCSrcS6zdT+7XPUXrcJQlsBqOM6IFp6FHTCqcD5DOliD7XwuxK0Dwh+fn658fHxXm0zNDR0xyOPPOLWe0+dOoVt27a9fO3atQXoZbeNkJCQjf0ljgBw7NgxVFVV5XVlPUZGRnpNvL3dnjtWY3R09E+6u5e1Wu35vhbwJ598Eg899JC+p5wMnOu+jd9SKrZJNePAtx6Dvfq/aG/UtqZCu4Jv2kttF1ZQW+UvwTd9CtFeDwhtLgkapxoERcRyqBI/hDJuLQDi5JnQAtF68YFaWisUCoSEhHj1YSWXyzFkyJA8d5dIOTk5+Pvf/77LbDYn9Mae4x1WbmlwcHC/jb3RaER5ebnSWfE4Qgi0Wm1OYGCgRwcynrQHLx94aLXaqp6+N4mJie8NHz68T/o0dOhQzJgxI1er1TbCW3WrRUuFezVkqACh9SRslf+HKuN/N5jIe/Zt67EvbeVUMO2D0Pw1qNgBUOpy3wjnA1nAo5AFZoLze4iAkNvPCE4ZScV7Ss9SiG1nwamTH6iltU6n87pVFhAQsDs0NPTRmpoat9r46KOPEBgYWLlgwYLb4aHe3HO8+WBolLrfmpmZiYiIiNs/8zyPmpoaHDp0yK0+VFdXo6OjI1WtVt+TqEWtVhdKEe+esllJbW/ixIlYs2bN4sjIyB3dvY7nebS3t0ebTKalFy9eXH8r5SDuOIhJSkpa70ru1bCwsPWjRo1acafPrEajwZIlS2AwGBqio6OfDQgI2K9SqW4/pB0OB3Jzc+natWsljX1WVhYGDx48zZWVqcviSDsueuhCcxa2b5+vVMauA+c3nLhutFKAUlChNVowHbgiNO2FaLss5bYFCAdOFQ9ZcBZkuqlBRK41OX2lJgVwUpebWisfqGX1nREO3qwjrlKpzvv7+3vUt3fffRfBwcF0+vTppDfydUq99oSEBCxatChn2LBhWXffUHa7HZcuXfpo586diz/77DOX2zSbzbBarakAypz0z+HNFHyEEEdv+AnL5XIEBATUBgQEvD5o0KDXx40bF7h//37jW2+9BQAwGAzQ6/XrXPQkaExLS8P27dsBAHPnzsWSJUvWx8XFretqLGpra3/7z3/+U/Iyf/Lkyavudivy3HK0XvZ4QKmjEfaqlyAP+3cqD/23IHAaE4isC0HkAeqAaKmgQtM+CC1Hu3W7uWe3gFOAyHwh858IWeBMcL7De3xUcJohEMwH7u2NrQ4Ml25EuzduxE2bNkGn09Hx48cP6PBNpVKJpKSkJc8880zF1atX1xcWFsLVciA8z+sfpLnXarWm2bNnE1EU6ZYtW5Ceng5XRUgmk2HIkCGrDAbDhujoaCxbtqzb8FKLxYJDhw6tLSoqktTHuXPnIjIycqPnpVnvsaNveGefkDrgaPgrBHOeUR7+E3B+I/VEpmkEkQOUBxWtvpQ3tYnNX0MwHoSkrOScEoRTg1PGgwuaBlnA5C6tRKc3tzKyS1FnuCaOUg/SunPx8ff3L4iMjFwx0K87KCho69ChQ10WR57nvb5dMBBQq9WYNWtWDCHkSnx8fKYUCzgkJGTj1KlTN4wZM2Ztd8IoiiIqKipq9uzZA6mRMGPGjBkt5eHt+rJaaPHqQIq2atgv/xdkviMaZKELwKkHQ+y4AMH0FcTWk5Kdr4k8CDLd5E4rUZPs1h1K5MF9cu0MuOzis3jx4hNdRZa4/4Cm3n4oSF66Ukr7LL2Uq1n24R0/2tq5c+cSqdmz1Go1srKySE/WptlsTt23b1+MlCTZQUFBmDVrlj0wMLAQHtetdpacQeiNSBEKob0EQnspiFwHypvcaoVThkERmQ0uYIJHZguR+XZ1VM/Uqh84deoUTp06xQYCnh/AQUKm/YaGhvVw/fS/TKfTld35Ga4up+/eC+4pmofneZw+fbpUqtU4Z84cDBs2LFzqXq7cxcdcL08fdVsYQRSQhz/nsTDeVMc+sTQYjIFKSUkJfvaznyUA2O7K69944w1kZGT0yd5wbW3tf3766aeS3pOcnIypU6fu9vPzM3lcQ6YL/xcQTg4qOnp/BIgchNMAhOs8gBGt3brpcKo4yHRTvDM5XUTQEI4l2GXcv/TWstpgMCAxMXFVX5RKvnkIs/706dOSrcb4+PiF7uyFu75RwvkBoqn3rp4owPnEg6hiwSkjAU4J6jBDtNWA2qq7PBThtOldWnyStZFvdv4HmT+7wxgM3OsaExoauhF9IO7nz5+vlGo13qwz9aw7YciSxJHIg9xf+vZomKrBBUyGPPgJcJrh5E6xo7w5QWzOq+SbPoPoxNeSyL3n/U8d17q8dgaDgbtTkbW5KzxSMJvNqTk5OQlSK5U+8cQT0Ov129z9XM51N5feSsZNINNlQBH5gp7zTSV3W4FErquSBc8liojnQRR6J4J2w2s9ETuq+/jaGYz7k7Fjx3aZisyb8DyPgoKC0k8++UTS++bNm4f09PQRnvjdui6Oqt5JK8Qp9ZDrfwwi9+/WmZDTjiXyoDlOQglLvJYYQrR84/yzfeLZ3dALhIWFYeLEiWwg7kPS09MREBDwNXo/k9HLUoUxKioKs2bNuqLT6co80iaXX6hJ7B1x1I4FUYaT26fWtitUbC2gYssJKraXUwhtt/1rZMEzxhNOdVfkziVQW43nx8l8Sxi1Og+RJOqh7G7oBZKTk7F8+fLdy5YtY4OBgeHKAxeTN6SkpGzv7UqgFosFhw8ffkPqIUxWVhaSkpIGe3rdctfFcfjNl3vXIZdobgqPYAFv/IKKlmJQewMgOgC5Pzif+DaZLgOcbyohipCTkAcC9jv3BgUIrUWQ+3iWlkloK2mgQpvTIeLUiewOQ685De+eP3/++ubm5tKdO3eyAcH9cRATERGxyhvRUN0dwnz77bffSPVpTE1NRUZGxlaNRuOxa43rBzLKUML5xFLRWgUv5x0DQMHf+Jjy1/8JKpjuWTaLHZVQRK+knCqeOPO5FDsqPO6GYMrtYkk9CEQZQtgtgd7c3C9bvHjxwpaWll05OTlsQNC/ZQ1WrFhRpdfr13aTLPakKym/4PkhTLLUDE+zZ89GXFzcMm8It1zKClzmPwHeFkfReBAO+zUqGL+4RxhvJc0V20vA128FUcVRZ6+hds/midrqqNh+xunfZAET3KlDxpBIeHj47qVLl75pMplePnHiBBsQ9FsCCej1+rU9pSzryerzZEl76xBGatadjIwMPPzww4t7yuYkiuLt+tveyQQOgNM9BkK86/ApWM6Bv/Fpj25CQutp8E174CyrOKGCR33gm/aBCq1OQpoU4HQZ7I5B36RRGzRo0CvLly/P7avEp/dr/PJA7pvVasXRo0ep0WhMdbeNq1evviR1OQ107jXq9fpuRd1ms+HYsWP0xo0bk712IHNziUmIehi8HTroUpZwKgJdpSyT+XlkNQqmL5xfr28aOFUsW1Kj7w4OkpOTp61YscIeFRXVq0IM7x4cPFxfXy/pOjmOa79fD2S6s/jy8/Pp22+/jZqaml3uhN12dHTg0KFDG6TG1C9YsAAjR44c3F20jiAIKCoqohs3bsSlS5cO9vTQ4KSG9smD5w48q0MZ4bYwOxq2g/JNzv0vQ570WvQNAy7n9hs1apRq5cqV/V5W1BVaWlrCDhw4kCMlK7iPjw9kMpkJD5DlyPM8zpw5Y3vvvfdQU1OD0tLSZGelIFw4hCmRajVGRUVhxowZFf7+/lXdCWNxcfG1d955BzU1NSgpKVFarVZv7Tne3oNTksZBdiolz2JvPxk17rnaiM3HqNhFHW5OnQSZ1sCsRvRPjZuJEyeS7Oxs+vvf/75f+1JVVYWioqJMk8lEb1mcoijCbDbj4sWLyMnJgdFolNRmcHAw1Gp14YNgOdrtdtTW1r5x+PDhl7ds2XL79wUFBZg6deq/S9m7vHkIM0LqIczcuXORmJg4zNl12mw21NXVvZGXl/fy5s2bv9e/GTNmvBQbG7vRa+IIma9DEbYY9iu/GyjSCM5PevUyam+kjvqtoKLFqdUoD3sa4NRMqfoJlUqF6dOn+5nN5rY7b7r+YONG74YPx8TEwFn9mIHA0aNHodfrt+t0uu2uJCX+4osvYLHcew8dP34clZWV28PDw3e4Is43Lc/Sjz/+WHKfz549i23bttE7t0va29vxzTffoKSkxOl7CgsLUVlZuSEqKmpjV0txt2JrZLrJRGbaT4W2M/2/DFMngSj0Euu42uCo/RNE25UutjBHQub/MLMa0e8lZNvnzZuXbDabK3bs2PFAXJNGo0FKSgr6IibZXdwRKGcUFxdj1KhRvn5+fu2uHMK4+7l5eXnIy8tzq38GgyHM3995dJ579jangjx8Ge6OVukXcQyeBRAJl0FFOGrfpkJbodNUaIRTQRH5C4BTMXUaAAQGBp5ftGjR4pkzZz4Q1zNz5kwkJyeP6KtDkv48ST9z5gwaGxvXunIIc/jw4Q1SI2E8pbCwsNvEvm7PEOc7lMjD/qNfv2hEEQZZ4HQiSRivbqK8+WCX8djysGdA1IOZ1TiAiIyM3LF8+fJl97tADh06FLNnzz7haczv/UJZWRkqKipe7q7MhSiKuHDhQoHUdGTeoKKiAhUVFc87HA7viiPAQa5/msj8DP02+IrwnwCcj6vJGmG/8iblb+zpUhhl2nGQ658izOl74BEdHb31xRdfzJw/f/59ew3PPvsskpOTJ/Sl1djfFBUVobW1Namrvzc3Nyfl5OQY3K117qX+pbq85yg0H6OA4OL+YwbE9jJQau/b5bR2DGSBM4hLJRgcplTH5d+WCu3F3ewUxEMR959BAHPdGajo9fr9L7zwgl6v1zf09yENJGYfWrVqFSZNmkR6O1nDQKOwsBC1tbX/T6fTTbjbv5TneRQWFlb84x//6Pf+BQYGjr67f07F0VH7J1DeOECHm4Aow6GIeWU0unXmpYBoh9hWRO21fwJ1XO+2PWX8/4DItCYmQQMbf3//xkWLFhGdTtfvbj5wMeHqkiVL3ktISHjxh2Qx3qKmpgbl5eXjExMT7zmEqq+vf8GdSBh4NyUaysvLDUlJSff0j7u/krsScIpQKOP+G0QRXNi1KHZAtNVSR+1Garv0arfCyCn1ne2pwtk+Yx9GlcDDE9+5c+eSjz76aPcTTzwx4MZq/Pjx+PWvf42PP/74lbVr15IhQ4ZIEkZvv7a/RbmgoAAmk2nu3WGGeXl57w2EOPrCwkKYzeZZLi2rOc0wiJZzA+zulINTRkIR8zI4TSJxtqdIhfZo8KYrvOkghKZ/OY2XvrPSIKeKhiL2N+DUiT84YQwODj7x/PPPjxcEwaWoldDQ0NKeBFKpVFYZDAbExMS47AytUqkq3I2kSU5OXvjqq69i4cKF+2prazNNJhMIId22yXEc4uPj8dxzz3mlqiQhBEqlEnq9HnFxcXlxcXHztFr3VyAKheLKyJEjERHhWtRXSEgIlEpllbfa6w2USiVaW1sz9Xr9nlvfoaampqWiKOKnP/0pBoJPbWtra2ZYWNj+O7/jxNkXRGw7Q21Va7yWYdvziqlacJpkyKNe/C7WmYoAtYIKHQaIlgJqrQHfchRi8xE4z8v4fVckTpMEReQqcOpBzGJkMBhw0XIcQTj1UNpV2YC+Xc6pwGnHQx72byAAqLWKUtEOKrSAWmtArRchtpVDtNd1W8L1O/efYMj8xkIe8bMRRBFUxr4CDAbDqVZ0tbQQmo9Sx5U3erbCen01HQzOJ6Hz1JnaAKENlDeC8i0uieF3zt0+IKp4yIJmQh78BGEJJRgMhlviCErhuLqZ8sbPuk4V5nLWHD0I8em07vp6qc4pwSljwPmmQh7yJIgPW0YzGAxPMoETAnn4M0FUaDeKzXldJGhwRRijoAhbBMgDIbYchdhxAaKt1mPBdaUWNvGJA6dOAhcwCTK/UcxaZDAYXrAcbx8CmxP4xv+tFFuOQrTVSYntA6cZDnlQFmSB0wgIARVtoG1FVGg7A7GjEtRWe9PNRvSWIoLIQ0F8YiFTJ4LTjkZnLWw5m2kGg+Fdcew8GLZBbP6aCi0nIXacB7XVo8sIGk4NzmcQOE0KZIGPg9MMJ85inEXrJUotFRA7LoA6roHaG+/YSxRdFmAi04LIA0GUoSDKKHA+CSC+KeB84gjAVtAMBqMXxfG7HIjXqdheBmqthGhvABWaAWoHKAGRaQB5IDhVFIg6CTLfFOJK3DMVbaD2Okpt9aCORlBHEyhvBsR2QLR1HsJQoTOShSgBmRrgNCCcBkTuD8h1IPIQEFUEiDKKEE7JZpXBYPStOH7P4dpxg1L+pjiCgMjUgDwomch15z2y2KgIKrQkQGivhGjtjNm+WUCLcKrOBLScZgRkmjLiatIJBoPB6BNxZDAYjAcclpuLwWAwmDgyGAwGE0cGg8Fwm/8PpmclDVTXuiMAAAAASUVORK5CYII="


# --- SERVER ROUTE (QUAN TRỌNG) ---
@app.route('/')
def index():
    ui_settings = _load_ui_settings()
    ui_zoom = ui_settings["zoom"]
    return render_template_string(
        HTML_TEMPLATE,
        ui_zoom=ui_zoom,
        ui_hide_top=ui_settings["hide_top"],
        ui_ios_os_trace=ui_settings["ios_os_trace"],
        ui_dark=ui_settings["theme"] == "dark",
        indiez_logo=INDIEZ_LOGO_DATA_URI,
        package_quick_filters={p: _load_package_quick_filters(p)[0] for p in PACKAGE_QUICK_FILTER_PLATFORMS},
        package_quick_filter_defaults={p: _default_package_quick_filters(p) for p in PACKAGE_QUICK_FILTER_PLATFORMS},
        native_file_dialog=bool(webview and getattr(webview, "windows", None)),
        load_ads_sheet_url=LOAD_ADS_SHEET_URL,
        device_names_sheet_url=SHARED_DEVICE_NAMES_SHEET_URL,
        ui_zoom_px=round(16 * ui_zoom, 2),
        ui_default_zoom=UI_DEFAULT_ZOOM,
        default_event_names=sorted(event_specific_params.keys()),
        current_profile_name=active_profile_name,
        profile_revision=profile_revision,
        default_ad_event_data=_default_ad_event_payload(),
        sdk_check_presets=_load_sdk_check_presets(),
    )


# --- Dependencies check: SDK init from the game log (Services Checker) ---
# The Services Checker "Dependencies check" tab runs the SDK Check engine for
# its "SDK Check" rows and reads the result per row: whether each SDK printed
# the expected version when the game started (the files only prove it is
# bundled). Same log parsing and version rules as the SDK Check tab.
dependencies_log_state = {"sdk_text": ""}


def _dependencies_init_results():
    """Per device: {network: {"adapter"|"native": {expected, actual, status}}}.

    A version not printed yet is CHECKING (not FAILED); "Removed" passes while
    the SDK stays absent, as in the SDK Check tab. Call with ``lock`` held.
    """
    devices = {}
    for dev in connected_devices_info:
        device_id = dev.get("id")
        if not device_id:
            continue
        state = sdk_check_runtime_state.get(device_id, {})
        networks = {}
        for key in sdk_check_expected_order:
            expected = sdk_check_expected_map.get(key) or {}
            block = state.get(key) or {}
            name = str(expected.get("display_name") or block.get("display_name") or key).strip()
            actual_adapter = block.get("adapter_version") or ("MISSING" if block.get("adapter_missing") else "")
            actual_native = block.get("native_version") if expected.get("source") == "cloudx" else block.get("sdk_version")
            columns = {}
            for column, expected_value, actual in (
                ("adapter", expected.get("adapter", ""), actual_adapter or ""),
                ("native", expected.get("sdk", ""), actual_native or ""),
            ):
                if not expected_value:
                    continue
                if not actual and expected_value.strip().casefold() != "removed":
                    status = "CHECKING"
                else:
                    status = _sdk_result_status(actual, expected_value)
                shown = actual
                if shown and shown.upper() not in {"NOT FOUND", "MISSING"}:
                    shown = _extract_sdk_comparable_version(shown, expected_value)
                columns[column] = {"expected": expected_value, "actual": shown or "", "status": status}
            if columns:
                networks[name] = columns
        devices[str(device_id)] = {"name": str(dev.get("name") or device_id), "networks": networks}
    return devices


# --- Config Check: Firebase RemoteConfig default values (game log) vs the config sheet ---
# The game prints every RemoteConfig key at start:
#   [[Firebase,RemoteConfig]] MobileFirebaseRemoteConfigService->_LogConfigs: {"label":"allConfigs","key":"X","defaultValue":"..."}
# Long values are cut by logcat into several lines (same TID, the tag repeated, joined with
# no separator). The sheet export (CSV/TSV) has one row per config: id, android, ios.
# Sheet values can hold api keys: they are never logged and are masked in the details.
CONFIG_CHECK_LOG_TAG = "[[Firebase,RemoteConfig]] "
CONFIG_CHECK_START_RE = re.compile(
    r'_LogConfigs: \{"label":"allConfigs","key":"([^"]+)","(value|defaultValue)":"(.*)$')
# A config without a value is printed as null (no quotes): not the same as "".
CONFIG_CHECK_NULL_RE = re.compile(
    r'_LogConfigs: \{"label":"allConfigs","key":"([^"]+)","(value|defaultValue)":null\}')
CONFIG_CHECK_ANDROID_RE = re.compile(r'\d\d-\d\d \d\d:\d\d:\d\d\.\d+\s+(\d+)\s+(\d+)\s+[VDIWEF] Unity\s*: (.*)$')
CONFIG_CHECK_STATUSES = ("MATCH", "MATCH_SPLIT_ARTIFACT", "PARTIAL_MATCH", "DIFF", "SHEET_JSON_INVALID",
                         "MISSING_IN_BUILD", "EXTRA_IN_BUILD")
CONFIG_CHECK_SECRET_KEY_RE = re.compile(r"(api[_-]?key|secret|token|password)", re.IGNORECASE)
CONFIG_CHECK_MAX_CONTINUATION = 2000
# The repository's read of a config prints its current value too, cut at other places:
#   [RemoteConfig] XRepository->Get: {"Name":"X","_currentValueString":"..."}
# With no remote value, the current value is the default: a space lost at a cut of the
# _LogConfigs print is still there in this one (and the other way round).
CONFIG_CHECK_GET_RE = re.compile(r'\[RemoteConfig\] (\S+?)->Get: \{"Name":"([^"]+)","_currentValueString":(.*)$')


# iOS syslog writes some characters as vis escapes: a backslash is \134 (so \" in a JSON
# string arrives as \134") and non-ASCII bytes are \M-x / \M^x (the "…" of a cut line is
# \M-b\M^@\M-&). iOS also cuts a long line at about 1000 characters and ends it with <…>:
# the rest of that value is not in the log at all.
CONFIG_CHECK_IOS_VIS_RE = re.compile(r'\\(?:([0-7]{3})|M-(.)|M\^(.)|\^(.))', re.S)
CONFIG_CHECK_TRUNCATED_MARK = "<\u2026>"


def _config_check_decode_ios(line):
    """An iOS syslog line with its vis escapes decoded back to text."""
    if "\\" not in line:
        return line
    out = bytearray()
    pos = 0
    for match in CONFIG_CHECK_IOS_VIS_RE.finditer(line):
        out += line[pos:match.start()].encode("utf-8")
        octal, meta, meta_ctrl, ctrl = match.groups()
        if octal:
            out.append(int(octal, 8) & 0xFF)
        elif meta is not None:
            out.append((ord(meta) | 0x80) & 0xFF)
        elif meta_ctrl is not None:
            out.append(((ord(meta_ctrl) ^ 0x40) | 0x80) & 0xFF)
        else:
            out.append((ord(ctrl) ^ 0x40) & 0xFF)
        pos = match.end()
    out += line[pos:].encode("utf-8")
    return out.decode("utf-8", errors="replace")


def _config_check_as_logged(text, entry):
    """A build value as the phone logged it: non-ASCII characters back to \\M-x / \\M^x.

    The comparison needs the decoded text; what the user reads must be the log's own text.
    """
    if not (entry or {}).get("ios_escapes"):
        return text
    out = []
    for char in str(text):
        if ord(char) < 0x80:
            out.append(char)
            continue
        for byte in char.encode("utf-8", errors="replace"):
            low = byte & 0x7F
            out.append("\\M^" + chr(low ^ 0x40) if low < 0x20 or low == 0x7F else "\\M-" + chr(low))
    return "".join(out)


def _config_check_build_text(entry, text):
    """The build value for a message, kept as logged: null stays null, an empty value is ""."""
    if entry.get("default_null") and not text:
        return "null"
    if not text:
        return '""'
    return _config_check_as_logged(_config_check_mask_text(text[:200]), entry)


def _config_check_minify(text):
    """The JSON text without the spaces/new lines outside strings (values kept as written)."""
    out = []
    in_string = escaped = False
    for char in str(text or ""):
        if in_string:
            out.append(char)
            if escaped:
                escaped = False
            elif char == "\\":
                escaped = True
            elif char == '"':
                in_string = False
        elif char == '"':
            in_string = True
            out.append(char)
        elif not char.isspace():
            out.append(char)
    return "".join(out)


def _config_check_unescape_partial(raw):
    """A JSON string body cut anywhere (maybe in the middle of an escape), unescaped."""
    for cut in range(0, 7):
        body = raw[:len(raw) - cut] if cut else raw
        try:
            return json.loads('"' + body + '"')
        except ValueError:
            continue
    return raw.replace('\\"', '"')


def _config_check_line_body(line):
    """(thread id or None, text after the tag) of a RemoteConfig log line, else None."""
    index = line.find(CONFIG_CHECK_LOG_TAG)
    if index < 0:
        return None
    match = CONFIG_CHECK_ANDROID_RE.search(line)
    return (match.group(2) if match else None), line[index + len(CONFIG_CHECK_LOG_TAG):]


def parse_config_check_log(text):
    """{key: {"value", "defaultValue", "split"}} from the game log (first print of a key wins).

    A value cut over several lines is joined back: following lines of the same thread
    (Android TID; any RemoteConfig line where the log has no TID, e.g. iOS) that carry the
    tag and do not start a new ->_LogConfigs. A space exactly at a cut is lost by logcat.
    """
    lines = [
        _config_check_decode_ios(line)
        if "RemoteConfig" in line and not CONFIG_CHECK_ANDROID_RE.search(line) else line
        for line in text.splitlines()
    ]
    out = {}
    ios_escapes = re.search(r"\\M[-^]", text) is not None
    for index, line in enumerate(lines):
        match = CONFIG_CHECK_START_RE.search(line)
        if not match:
            null = CONFIG_CHECK_NULL_RE.search(line)
            if null:
                entry = out.setdefault(null.group(1), {"value": None, "defaultValue": None, "split": False})
                if null.group(2) == "defaultValue" and entry["defaultValue"] is None:
                    entry["default_null"] = True
            continue
        key, kind, buf = match.group(1), match.group(2), match.group(3)
        entry = out.setdefault(key, {"value": None, "defaultValue": None, "split": False})
        if entry[kind] is not None or (kind == "defaultValue" and entry.get("default_null")):
            continue
        if buf.endswith(CONFIG_CHECK_TRUNCATED_MARK):
            # iOS cut this line: the rest of the value is not in the log.
            entry[kind] = _config_check_unescape_partial(buf[:-len(CONFIG_CHECK_TRUNCATED_MARK)])
            if kind == "defaultValue":
                entry["truncated"] = True
            continue
        start = _config_check_line_body(line)
        tid = start[0] if start else None
        j = index + 1
        while not buf.endswith('"}') and j < len(lines) and j - index <= CONFIG_CHECK_MAX_CONTINUATION:
            part = _config_check_line_body(lines[j])
            j += 1
            if part is None or (tid is not None and part[0] != tid):
                continue
            if "->_LogConfigs" in part[1]:
                break  # the next config started: this value was cut short
            if tid is None and re.match(r'\S+->\w+: ', part[1]):
                break  # another print of the service, not the rest of this value
            buf += part[1]
            entry["split"] = True
        if tid is None and not buf.endswith('"}'):
            # iOS can also cut a line without the <…> mark: the value has no end.
            entry[kind] = _config_check_unescape_partial(buf)
            if kind == "defaultValue":
                entry["truncated"] = True
            continue
        raw = buf[:-2] if buf.endswith('"}') else buf
        try:
            entry[kind] = json.loads('"' + raw + '"')
        except ValueError:
            entry[kind] = raw.replace('\\"', '"')
    for key, (current, cuts) in _parse_config_check_get_prints(lines).items():
        if key in out:
            out[key]["current"] = current
            out[key]["current_cuts"] = cuts
    if ios_escapes:
        for entry in out.values():
            entry["ios_escapes"] = True
    return out


def _parse_config_check_get_prints(lines):
    """{key: (current value string, cuts)} from the first complete "->Get" print of each config.

    cuts: the plain text just before and after each place where the log cut the value.
    """
    found = {}
    decoder = json.JSONDecoder()
    for index, line in enumerate(lines):
        match = CONFIG_CHECK_GET_RE.search(line)
        if not match or match.group(2) in found:
            continue
        repo, key, buf = match.group(1), match.group(2), match.group(3)
        if buf.endswith(CONFIG_CHECK_TRUNCATED_MARK):
            continue  # cut by iOS: not a complete value
        tid_match = CONFIG_CHECK_ANDROID_RE.search(line)
        tid = tid_match.group(2) if tid_match else None
        prefix = f"[RemoteConfig] {repo}->Get: "
        j = index + 1
        value = None
        cuts = []
        while value is None:
            try:
                value = decoder.raw_decode(buf)[0]
                break
            except ValueError:
                pass
            if j >= len(lines) or j - index > CONFIG_CHECK_MAX_CONTINUATION:
                break
            next_line = lines[j]
            j += 1
            at = next_line.find(prefix)
            if at < 0:
                continue
            next_tid = CONFIG_CHECK_ANDROID_RE.search(next_line)
            if tid is not None and (not next_tid or next_tid.group(2) != tid):
                continue
            body = next_line[at + len(prefix):]
            if body.startswith("{"):
                break  # a new print started: this one was cut short
            before = re.search(r'[^\\"]*$', buf).group(0)[-20:]
            after = re.match(r'[^\\"]*', body).group(0)[:20]
            if before and after:
                cuts.append((before, after))
            buf += body
        if isinstance(value, str):
            found[key] = (value, cuts)
    return found


def parse_config_check_sheet(text, platform="android"):
    """Rows of the sheet export: {"values": {name: value}, "fallback": [names], "column": label}.

    With a header that has "android" / "ios" columns, the platform's column is used; an
    empty iOS cell means the same value as Android (the sheet fills iOS only when it
    differs). Without such a header the 2nd column is the value.
    """
    csv.field_size_limit(10 ** 8)
    text = text.lstrip("\ufeff")
    delimiter = "\t" if "\t" in text.split("\n", 1)[0] or ("\t" in text and "," not in text.split("\n", 1)[0]) else ","
    rows = [row for row in csv.reader(io.StringIO(text), delimiter=delimiter) if row and row[0].strip()]
    values, fallback = {}, []
    if not rows:
        return {"values": values, "fallback": fallback, "column": ""}
    header = [cell.strip().casefold() for cell in rows[0]]
    platform = "ios" if platform == "ios" else "android"
    if header[:3] == ["#", "config", "status"]:
        # The tab's own Export (#, Config, Status, Details, Notes), picked by mistake.
        return {"values": {}, "fallback": [], "column": "",
                "error": "Đây là file kết quả Export của Default Config (cột #, Config, Status...), "
                         "không phải sheet config. Chọn file sheet export có cột id, android, ios."}
    if "android" in header or "ios" in header:
        own = header.index(platform) if platform in header else None
        android = header.index("android") if "android" in header else None
        for row in rows[1:]:
            name = row[0].strip()
            value = row[own] if own is not None and own < len(row) else ""
            if not value.strip() and platform == "ios" and android is not None and android < len(row):
                value = row[android]
                if value.strip():
                    fallback.append(name)
            values[name] = value
        return {"values": values, "fallback": fallback, "column": platform}
    for row in rows:
        name = row[0].strip()
        if name.casefold() in {"id", "config", "name", "key", "config name"}:
            continue
        values[name] = row[1] if len(row) > 1 else ""
    if values and all(name.isdigit() for name in values):
        # First column is a row number, not a config name: a wrong file or column layout.
        return {"values": {}, "fallback": [], "column": "",
                "error": "Cột đầu của sheet toàn là số thứ tự, không phải tên config. "
                         "Chọn file sheet export có cột id (tên config), android, ios."}
    return {"values": values, "fallback": fallback, "column": "value"}


def _config_check_json(text):
    try:
        return json.loads(text), None
    except ValueError as exc:
        return None, _config_check_json_error(text, exc)


CONFIG_CHECK_INVISIBLE_CHARS = {"\u200b": "zero-width space U+200B", "\u200c": "zero-width non-joiner U+200C",
                                "\u200d": "zero-width joiner U+200D", "\u2060": "word joiner U+2060",
                                "\ufeff": "BOM U+FEFF", "\u00a0": "non-breaking space U+00A0"}
# Python's JSON errors, said in Vietnamese for the Default Config details.
CONFIG_CHECK_JSON_ERRORS_VI = (
    ("Expecting property name enclosed in double quotes", "sau dấu phẩy phải là một tên key trong dấu nháy kép, ở đây lại có ký tự thừa (hoặc thừa dấu phẩy trước dấu đóng)"),
    ("Expecting ',' delimiter", "thiếu dấu phẩy giữa hai phần tử"),
    ("Expecting ':' delimiter", "thiếu dấu hai chấm sau tên key"),
    ("Expecting value", "thiếu giá trị (hoặc có ký tự không hợp lệ)"),
    ("Extra data", "có ký tự thừa sau khi JSON đã đóng"),
    ("Unterminated string starting at", "chuỗi mở dấu nháy nhưng không đóng"),
    ("Invalid control character at", "có xuống dòng/tab nằm trong chuỗi"),
    ("Invalid \\escape", "dấu \\ escape không hợp lệ"),
)


def _config_check_json_error(text, exc):
    """A plain sentence for a sheet cell that is not JSON, with the text around the error."""
    message = getattr(exc, "msg", str(exc))
    position = getattr(exc, "pos", None)
    if not str(text or "").strip():
        return "Ô sheet trống."
    stripped = str(text).strip()
    if len(stripped) <= 3 and stripped[:1] not in '{["' and not stripped[:1].isdigit():
        return f"Ô sheet chỉ có «{stripped}», không phải JSON (có thể gõ nhầm)."
    for english, vietnamese in CONFIG_CHECK_JSON_ERRORS_VI:
        if str(message).startswith(english):
            message = vietnamese
            break
    where = ""
    if isinstance(position, int):
        line = getattr(exc, "lineno", 1)
        column = getattr(exc, "colno", position + 1)
        lines = str(text).splitlines() or [""]
        line_text = lines[line - 1] if 0 < line <= len(lines) else ""
        before, after = line_text[:column - 1].strip(), line_text[column - 1:].strip()
        marked = _config_check_mask_text(f"{before[-60:]} ▶{after[:40]}")
        where = f" Lỗi ở dòng {line} của ô, chỗ dấu ▶: «{marked}»"
    return f"Giá trị trên sheet không phải JSON hợp lệ: {message}.{where}"


def _config_check_unescape(text):
    """The text with its \\" escapes removed (as copied from the log), or None."""
    try:
        return json.loads('"' + text.replace("\n", "\\n").replace("\t", "\\t") + '"')
    except ValueError:
        return text.replace('\\"', '"')


def _config_check_repair_sheet(text):
    """(repaired text, [what was wrong]) for the usual sheet mistakes, or (None, []) if none fits."""
    problems = []
    repaired = text
    found = sorted({name for char, name in CONFIG_CHECK_INVISIBLE_CHARS.items() if char in repaired})
    if found:
        for char in CONFIG_CHECK_INVISIBLE_CHARS:
            repaired = repaired.replace(char, "" if char != "\u00a0" else " ")
        problems.append(f"có ký tự vô hình ({', '.join(found)}), mắt không thấy nhưng làm hỏng JSON")
    if '\\"' in repaired and _config_check_json(repaired)[0] is None:
        try:
            unescaped = json.loads('"' + repaired.replace("\n", "\\n") + '"')
        except ValueError:
            unescaped = repaired.replace('\\"', '"')
        repaired = unescaped
        problems.append('dấu nháy bị viết thành \\" (có dấu \\ phía trước) thay vì "')
    if not problems or _config_check_json(repaired)[0] is None:
        return None, []
    return repaired, problems


def _config_check_dump(value):
    return json.dumps(value, ensure_ascii=False)


def _config_check_diff(sheet, log, path=""):
    if type(sheet) != type(log):
        return [{"path": path or "$", "kind": "type", "sheet": sheet, "log": log}]
    out = []
    if isinstance(sheet, dict):
        for key in sorted(set(sheet) | set(log)):
            sub = f"{path}.{key}"
            if key not in sheet:
                out.append({"path": sub, "kind": "log_only", "sheet": None, "log": log[key]})
            elif key not in log:
                out.append({"path": sub, "kind": "sheet_only", "sheet": sheet[key], "log": None})
            else:
                out += _config_check_diff(sheet[key], log[key], sub)
    elif isinstance(sheet, list):
        if len(sheet) != len(log):
            out.append({"path": path or "$", "kind": "length", "sheet": len(sheet), "log": len(log)})
        for index, (left, right) in enumerate(zip(sheet, log)):
            out += _config_check_diff(left, right, f"{path}[{index}]")
    elif sheet != log:
        out.append({"path": path or "$", "kind": "value", "sheet": sheet, "log": log})
    return out


def _config_check_spaces_only(sheet, log):
    return (isinstance(sheet, str) and isinstance(log, str) and sheet != log
            and sheet.replace(" ", "") == log.replace(" ", ""))


def _config_check_space_lost_at_cut(sheet, log, cuts):
    """True when the log text only misses the space(s) at the places where the log was cut."""
    if not _config_check_spaces_only(sheet, log):
        return False
    for before, after in cuts or ():
        log = log.replace(before + after, before + " " + after, 1)
    return sheet == log


def _config_check_mask(path, value):
    if CONFIG_CHECK_SECRET_KEY_RE.search(str(path or "")) and value not in (None, ""):
        return "***"
    if isinstance(value, (dict, list)):
        return _config_check_mask_json(value)
    return value


def _config_check_mask_json(value):
    if isinstance(value, dict):
        return {key: ("***" if CONFIG_CHECK_SECRET_KEY_RE.search(str(key)) and item not in (None, "")
                      else _config_check_mask_json(item)) for key, item in value.items()}
    if isinstance(value, list):
        return [_config_check_mask_json(item) for item in value]
    return value


def _config_check_detail_text(item, entry=None):
    sheet = _config_check_mask(item["path"], item["sheet"])
    log = _config_check_mask(item["path"], item["log"])
    # The sheet is always right: every message says what the build (log) gets wrong.
    if item["kind"] == "type":
        kinds = {"NoneType": "null"}
        log_type, sheet_type = (kinds.get(type(item[side]).__name__, type(item[side]).__name__) for side in ("log", "sheet"))
        return (f"{item['path']}: build (log) sai kiểu dữ liệu, build là {log_type}, sheet là {sheet_type}: "
                f"build = {_config_check_as_logged(_config_check_dump(log)[:160], entry)} | sheet = {_config_check_dump(sheet)[:160]}")
    if item["kind"] == "length":
        gap = item["log"] - item["sheet"]
        return (f"{item['path']}: build (log) {'dư' if gap > 0 else 'thiếu'} {abs(gap)} phần tử, "
                f"build có {item['log']}, sheet có {item['sheet']}")
    if item["kind"] == "log_only":
        return f"{item['path']}: build (log) dư = {_config_check_as_logged(_config_check_dump(log)[:160], entry)}, sheet không có"
    if item["kind"] == "sheet_only":
        return f"{item['path']}: build (log) thiếu, sheet = {_config_check_dump(sheet)[:160]}"
    return f"{item['path']}: build (log) sai giá trị, build = {_config_check_as_logged(_config_check_dump(log)[:160], entry)} | sheet = {_config_check_dump(sheet)[:160]}"


def _config_check_mask_text(text):
    """Mask "api_key":"..." style values in a raw (non-JSON) text shown in the UI."""
    return re.sub(r'((?:api[_-]?key|secret|token|password)\\?"\s*:\s*\\?")[^"\\]*', r"\1***",
                  str(text or ""), flags=re.IGNORECASE)


def _config_check_extra_row(key, entry):
    """A config the build has and the sheet does not: show the build's value."""
    remote_empty = not entry.get("value")
    text = entry.get("defaultValue") if entry.get("defaultValue") is not None else ""
    from_get = bool(entry.get("truncated") and remote_empty and entry.get("current"))
    if from_get:
        text = entry["current"]
    row = {"key": key, "status": "EXTRA_IN_BUILD", "detail": [], "from_android": False,
           "remote_empty": remote_empty, "split_in_log": entry.get("split", False)}
    if from_get:
        row["from_get"] = True
    value, _ = _config_check_json(text)
    if isinstance(value, (dict, list)):
        shown = _config_check_mask(key, value)
        compact = _config_check_as_logged(json.dumps(shown, ensure_ascii=False), entry)
        if len(compact) <= 160:
            row["detail"] = [f"Giá trị trong build = {compact}"]
        else:
            row["detail"] = [f"Giá trị trong build ({len(compact)} ký tự), bấm để xem",
                             _config_check_as_logged(json.dumps(shown, ensure_ascii=False, indent=2), entry)]
        row["log_json"] = value  # offered as a download, like DIFF rows
    elif str(text).strip():
        shown = _config_check_mask(key, text)
        row["detail"] = [f"Giá trị trong build = {_config_check_as_logged(_config_check_mask_text(shown), entry) if shown != '***' else shown}"]
    else:
        row["detail"] = [f"Giá trị trong build = {_config_check_build_text(entry, text)}"]
    return row


def compare_config_check(log_cfg, sheet_values, fallback=()):
    """One row per sheet config, then the build's extra configs. Status: see CONFIG_CHECK_STATUSES."""
    results = []
    fallback = set(fallback or ())
    lower_keys = {key.casefold(): key for key in log_cfg}
    for name, sheet_text in sheet_values.items():
        entry = log_cfg.get(name)
        if entry is None:
            hint = lower_keys.get(name.casefold())
            results.append({"key": name, "status": "MISSING_IN_BUILD",
                            "detail": [f"Build có '{hint}': chỉ khác chữ hoa/thường với tên trên sheet"] if hint else [],
                            "from_android": name in fallback})
            continue
        log_text = entry["defaultValue"] if entry["defaultValue"] is not None else ""
        row = {"key": name, "remote_empty": not entry.get("value"), "split_in_log": entry["split"],
               "from_android": name in fallback, "detail": []}
        sheet_json, sheet_error = _config_check_json(sheet_text)
        invisible = sorted({label for char, label in CONFIG_CHECK_INVISIBLE_CHARS.items() if char in sheet_text})
        if invisible and not any(char in log_text for char in CONFIG_CHECK_INVISIBLE_CHARS):
            # Invisible characters (zero-width space...) pasted into the cell: Firebase shows
            # them when the value is pasted there, so the content is compared without them.
            cleaned = sheet_text
            for char in CONFIG_CHECK_INVISIBLE_CHARS:
                cleaned = cleaned.replace(char, "" if char != "\u00a0" else " ")
            cleaned_json, cleaned_error = _config_check_json(cleaned)
            if cleaned_json is not None or sheet_json is None:
                sheet_text, sheet_json, sheet_error = cleaned, cleaned_json, cleaned_error
                row["sheet_invisible"] = invisible
        if sheet_json is None and '\\"' in sheet_text:
            # A value copied from the log keeps its \\" escapes: compare it unescaped.
            unescaped = _config_check_unescape(sheet_text)
            unescaped_json, _ = _config_check_json(unescaped) if unescaped is not None else (None, None)
            if unescaped_json is not None:
                sheet_text, sheet_json, sheet_error = unescaped, unescaped_json, None
                row["sheet_escaped"] = True
        if entry.get("truncated") and row["remote_empty"] and entry.get("current"):
            # iOS cut the _LogConfigs line, but the repository's ->Get print has the whole
            # value over several lines (no remote value: the current value is the default).
            log_text = entry["current"]
            row["from_get"] = True
        elif entry.get("truncated") and log_text and sheet_text.strip():
            # iOS cut the log line: only the beginning of the value can be compared.
            sheet_min, log_min = _config_check_minify(sheet_text), _config_check_minify(log_text)
            row["truncated_in_log"] = True
            if sheet_min.startswith(log_min):
                row["status"] = "PARTIAL_MATCH"
                row["detail"] = [f"Log iOS bị cắt nên chỉ có {len(log_min)}/{len(sheet_min)} ký tự đầu của giá trị. "
                                 "Phần có trong log khớp với sheet; phần sau không có trong log nên không kiểm được."]
            else:
                at = next((i for i, (a, b) in enumerate(zip(sheet_min, log_min)) if a != b), min(len(sheet_min), len(log_min)))
                row["status"] = "DIFF"
                row["detail"] = [f"Giá trị trong build khác sheet ngay từ ký tự thứ {at + 1}: "
                                 f"sheet «{_config_check_mask_text(sheet_min[max(0, at - 30):at + 50])}…» | "
                                 f"build «{_config_check_as_logged(_config_check_mask_text(log_min[max(0, at - 30):at + 50]), entry)}…». "
                                 f"(Log iOS bị cắt nên chỉ so được {len(log_min)} ký tự đầu.)"]
            results.append(row)
            continue
        log_json, _ = _config_check_json(log_text)
        # The ->Get print (current value) is the default too when no remote value is set.
        current_text = entry.get("current")
        current_json = None
        if current_text is not None and row["remote_empty"]:
            current_json, _ = _config_check_json(current_text)
        # Valid JSON whose content became a key name (a broken export of the sheet cell).
        if isinstance(sheet_json, dict) and any('":' in key for key in sheet_json):
            bad = next(key for key in sheet_json if '":' in key)
            sheet_json, sheet_error = None, f"Sai cấu trúc: cả đoạn JSON bị biến thành tên của một key ('{_config_check_mask_text(bad[:60])}...')"
        if sheet_text.strip() == log_text.strip():
            row["status"] = "MATCH"
            if entry.get("default_null"):
                row["detail"] = ["Giá trị trong build = null"]
        elif entry.get("default_null") and not log_text and sheet_text.strip() == "null":
            row["status"] = "MATCH"
        elif sheet_json is not None and isinstance(log_json, (dict, list)):
            diffs = _config_check_diff(sheet_json, log_json)
            if diffs and isinstance(current_json, type(log_json)):
                # A difference the other print does not have was a space lost at a cut.
                current_paths = {item["path"] for item in _config_check_diff(sheet_json, current_json)}
                confirmed = [item for item in diffs if item["path"] not in current_paths
                             and item["kind"] == "value" and _config_check_spaces_only(item["sheet"], item["log"])]
                if confirmed:
                    row["confirmed_by_get"] = [item["path"] for item in confirmed]
                    diffs = [item for item in diffs if item not in confirmed]
            if row.get("from_get"):
                # Beside real differences, a space lost at a cut of the ->Get print is only noise.
                lost = [item for item in diffs if item["kind"] == "value" and _config_check_space_lost_at_cut(
                    item["sheet"], item["log"], entry.get("current_cuts"))]
                if lost and len(lost) < len(diffs):
                    row["space_lost_at_cut"] = [item["path"] for item in lost]
                    diffs = [item for item in diffs if item not in lost]
            if not diffs:
                row["status"] = "MATCH"
            elif all(item["kind"] == "value" and _config_check_spaces_only(item["sheet"], item["log"]) for item in diffs):
                row["status"] = "MATCH_SPLIT_ARTIFACT"
            else:
                row["status"] = "DIFF"
            row["detail"] = [_config_check_detail_text(item, entry) for item in diffs]
        elif not sheet_text.strip():
            # An empty cell is not "use the build value": the sheet does not say what to expect.
            row["status"] = "DIFF"
            row["detail"] = ["Ô sheet trống, nhưng build có giá trị default: "
                             + _config_check_as_logged(_config_check_mask_text(log_text[:200]), entry)]
        elif sheet_json is None and isinstance(log_json, (dict, list)):
            row["status"] = "SHEET_JSON_INVALID"
            repaired, problems = _config_check_repair_sheet(sheet_text)
            if repaired is None:
                row["detail"] = [sheet_error]
            else:
                fixed = _config_check_diff(_config_check_json(repaired)[0], log_json)
                lead = "Giá trị trên sheet không phải JSON hợp lệ: " + "; ".join(problems) + "."
                if not fixed:
                    row["fixed_matches"] = True
                    row["detail"] = [lead + " Sửa lỗi này thì giá trị khớp với build."]
                else:
                    row["detail"] = [lead + " Sửa lỗi này rồi vẫn khác build:"] + [
                        _config_check_detail_text(item, entry) for item in fixed]
        elif _config_check_spaces_only(sheet_text, log_text):
            row["status"] = "MATCH_SPLIT_ARTIFACT"
        else:
            row["status"] = "DIFF"
            row["detail"] = [f"build (log) sai giá trị, build = {_config_check_build_text(entry, log_text)} | sheet = {_config_check_mask_text(sheet_text[:200])}"]
        if row["status"] in {"DIFF", "SHEET_JSON_INVALID"} and isinstance(log_json, (dict, list)):
            row["log_json"] = log_json  # the build's value, offered as a download
        results.append(row)
    # A build value equal to (the start of) another config's value: probably assigned by mistake.
    full_values = {key: _config_check_minify(item.get("current") if item.get("current") and not item.get("value")
                                                else (item.get("defaultValue") or ""))
                   for key, item in log_cfg.items()}
    for row in results:
        if row["status"] != "DIFF" or row["key"] not in log_cfg:
            continue
        own = _config_check_minify(log_cfg[row["key"]].get("defaultValue") or "")
        if len(own) < 20:
            continue
        twins = [key for key, value in full_values.items()
                 if key != row["key"] and value and (value == own or (log_cfg[row["key"]].get("truncated") and value.startswith(own)))]
        if twins:
            row["detail"].insert(0, f"Default của {row['key']} trong build giống hệt giá trị của {', '.join(twins)}: "
                                    "có thể build đang gán nhầm config.")
            continue
        # Same shape as another config (same first key), while the sheet has another shape.
        first_key = re.match(r'\{"([^"]+)"', own)
        sheet_first = re.match(r'\{"([^"]+)"', _config_check_minify(sheet_values.get(row["key"], "")))
        if first_key and (not sheet_first or sheet_first.group(1) != first_key.group(1)):
            alike = [key for key, value in full_values.items()
                     if key != row["key"] and value.startswith('{"' + first_key.group(1) + '"')]
            if alike:
                row["detail"].insert(0, f"Default của {row['key']} trong build có dạng giống {', '.join(alike)} "
                                        f"(bắt đầu bằng \"{first_key.group(1)}\"), còn sheet thì khác hẳn: "
                                        "có thể build đang gán nhầm config hoặc dùng dữ liệu cũ.")
    for key in sorted(set(log_cfg) - set(sheet_values)):
        results.append(_config_check_extra_row(key, log_cfg[key]))
    return results


# Last Default Config results: the build's JSON is kept here (not sent with the results,
# it can hold api keys) until the page asks for one config's download.
config_check_cache = {}
config_check_cache_lock = threading.Lock()
CONFIG_CHECK_CACHE_SIZE = 8


@app.post('/api/load-ads/open-sheet')
def api_load_ads_open_sheet():
    """Open the Load Ads spreadsheet in the default browser (desktop app only)."""
    return _open_sheet_in_browser(LOAD_ADS_SHEET_URL)


@app.post('/api/devices/open-sheet')
def api_devices_open_sheet():
    """Open the shared device names spreadsheet in the default browser (desktop app only)."""
    return _open_sheet_in_browser(SHARED_DEVICE_NAMES_SHEET_URL)


def _open_sheet_in_browser(url):
    """The URL is fixed on the server; nothing from the request is opened. Without
    an app window (the page is in a browser, maybe on another machine) the
    page opens the link itself.
    """
    if not (webview and getattr(webview, "windows", None)):
        return jsonify({"ok": False})
    try:
        import webbrowser
        opened = bool(webbrowser.open(url, new=2))
    except Exception:
        opened = False
    return jsonify({"ok": opened})


@app.post('/api/config-check')
def api_config_check():
    """Default Config tab: RemoteConfig defaults printed by the game vs the config sheet."""
    log_files = [item for item in request.files.getlist('log_file') if item and item.filename]
    sheet_files = [item for item in request.files.getlist('sheet_file') if item and item.filename]
    if not log_files:
        return jsonify({'success': False, 'error': 'Select the game log.'})
    if len(log_files) > 1 or len(sheet_files) > 1:
        return jsonify({'success': False, 'error': 'Chọn 1 file thôi cho mỗi ô.'})
    log_file = log_files[0]
    if not log_file.filename.lower().endswith('.log'):
        return jsonify({'success': False, 'error': f'Game log chỉ nhận file .log (đã chọn: {os.path.basename(log_file.filename)}).'})
    platform_name = "ios" if str(request.form.get('platform', '')).lower() == "ios" else "android"
    sheet_file = sheet_files[0] if sheet_files else None
    if sheet_file is not None and not sheet_file.filename.lower().endswith('.csv'):
        return jsonify({'success': False, 'error': f'Config sheet chỉ nhận file .csv (đã chọn: {os.path.basename(sheet_file.filename)}).'})
    if sheet_file is not None:
        sheet_text = sheet_file.read().decode('utf-8-sig', errors='replace')
        sheet_name = sheet_file.filename
    else:
        sheet_text = request.form.get('sheet_text', '')
        sheet_name = 'pasted'
    if not sheet_text.strip():
        return jsonify({'success': False, 'error': 'Select the sheet file or paste the sheet.'})
    try:
        log_cfg = parse_config_check_log(log_file.read().decode('utf-8', errors='replace'))
        if not log_cfg:
            return jsonify({'success': False, 'error': 'No RemoteConfig values found in the log '
                            '(expected [[Firebase,RemoteConfig]] ...->_LogConfigs lines). Use the _full.log of a game start.'})
        sheet = parse_config_check_sheet(sheet_text, platform_name)
        if sheet.get("error"):
            return jsonify({'success': False, 'error': sheet["error"]})
        if not sheet["values"]:
            return jsonify({'success': False, 'error': 'No configs found in the sheet.'})
        results = compare_config_check(log_cfg, sheet["values"], sheet["fallback"])
    except Exception as exc:
        # Never log the sheet or log content: it can hold api keys.
        logging.error("Default Config check failed: %s", exc.__class__.__name__)
        return jsonify({'success': False, 'error': f'Config check failed: {exc.__class__.__name__}'})
    token = uuid.uuid4().hex
    downloads = {}
    for row in results:
        log_json = row.pop("log_json", None)
        row["has_log_json"] = log_json is not None
        if log_json is not None:
            downloads[row["key"]] = json.dumps(log_json, ensure_ascii=False, separators=(",", ":"))
    with config_check_cache_lock:
        config_check_cache[token] = downloads
        while len(config_check_cache) > CONFIG_CHECK_CACHE_SIZE:
            config_check_cache.pop(next(iter(config_check_cache)))
    return jsonify({
        'success': True,
        'platform': platform_name,
        'token': token,
        'log_filename': log_file.filename,
        'log_count': len(log_cfg),
        'sheet_name': sheet_name,
        'sheet_count': len(sheet["values"]),
        'sheet_column': sheet["column"],
        'fallback_count': len(sheet["fallback"]),
        'results': results,
    })


CONFIG_CHECK_SAVE_MAX_BYTES = 50 * 1024 * 1024
CONFIG_CHECK_SAVE_TYPES = {
    ".csv": ("CSV files (*.csv)", "All files (*.*)"),
    ".json": ("JSON files (*.json)", "All files (*.*)"),
}


@app.post('/api/config-check/save-file')
def api_config_check_save_file():
    """Desktop app: save a Default Config export (CSV / build JSON) through the native
    Save dialog. Qt WebEngine on Windows ignores the page's <a download> links."""
    payload = request.get_json(silent=True)
    if not isinstance(payload, dict) or not isinstance(payload.get("content"), str):
        return jsonify({"ok": False, "error": "invalid_request"}), 400
    content = payload["content"]
    if len(content.encode("utf-8")) > CONFIG_CHECK_SAVE_MAX_BYTES:
        return jsonify({"ok": False, "error": "file_too_large"}), 400
    filename = os.path.basename(str(payload.get("filename") or "")).strip()
    filename = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", filename)
    extension = os.path.splitext(filename)[1].lower()
    if not filename or extension not in CONFIG_CHECK_SAVE_TYPES:
        return jsonify({"ok": False, "error": "invalid_filename"}), 400
    export_dir = _default_export_dir(os.path.join(_user_data_dir(), "exports"))
    path = os.path.join(export_dir, filename)
    try:
        if webview and getattr(webview, "windows", None):
            selected = webview.windows[0].create_file_dialog(
                webview.SAVE_DIALOG,
                directory=export_dir,
                save_filename=filename,
                file_types=CONFIG_CHECK_SAVE_TYPES[extension],
            )
            if not selected:
                return jsonify({"ok": False, "cancelled": True})
            path = selected[0] if isinstance(selected, (list, tuple)) else selected
    except Exception:
        logging.exception("Default Config save dialog failed")
    try:
        tmp_path = f"{path}.tmp"
        # newline="" keeps the CSV's own line ends; utf-8 keeps the BOM the page adds for Excel.
        with open(tmp_path, "w", encoding="utf-8", newline="") as handle:
            handle.write(content)
        os.replace(tmp_path, path)
    except OSError as exc:
        return jsonify({"ok": False, "error": str(exc)}), 500
    return jsonify({"ok": True, "path": path})


@app.post('/api/config-check/log-json')
def api_config_check_log_json():
    """The build's value of one config (minified JSON), for the Download button."""
    with config_check_cache_lock:
        downloads = config_check_cache.get(request.form.get('token', ''))
    if downloads is None:
        return jsonify({'success': False, 'error': 'Run the check again: this result is no longer kept.'})
    value = downloads.get(request.form.get('key', ''))
    if value is None:
        return jsonify({'success': False, 'error': 'No JSON from the build for this config.'})
    return jsonify({'success': True, 'json': value})


@app.post('/api/dependencies-log/start')
def start_dependencies_log():
    """Run the SDK Check engine on the given rows; clear=1 restarts it."""
    payload = request.get_json(silent=True) or {}
    sdk_text = str(payload.get("sdk_text") or "")
    clear = str(payload.get("clear") or "").lower() in {"1", "true", "yes"}
    # Only an explicit clear (new analysis / Restart log check) or a stopped
    # engine restarts it. A live refresh never does: another page (a second
    # window, an old tab) polling other rows must not wipe the versions this
    # check already read from the game log.
    with lock:
        restart = clear or not sdk_check_active or not dependencies_log_state.get("sdk_text")
    if restart and sdk_text.strip():
        sdk_check({"text": sdk_text})
        with lock:
            dependencies_log_state["sdk_text"] = sdk_text
    return get_dependencies_log_status()


@app.get('/api/dependencies-log/platform')
def get_dependencies_log_platform():
    """Platform selected in EventInspector; the Dependencies tab follows it."""
    with lock:
        return jsonify({"platform": active_platform})


@app.get('/api/dependencies-log/status')
def get_dependencies_log_status():
    with lock:
        return jsonify({
            "active": bool(sdk_check_active),
            "paused": bool(is_paused),
            "platform": active_platform,
            "connected": [str(d.get("name") or d.get("id")) for d in connected_devices_info if d.get("id")],
            "devices": _dependencies_init_results(),
        })


@app.get('/api/sdk-check-presets')
def get_sdk_check_presets():
    refresh_requested = request.args.get("refresh", "").strip().lower() in {"1", "true", "yes"}
    presets, source = _fetch_sdk_check_presets(force_remote=refresh_requested)
    return jsonify({
        'ok': bool(presets),
        'source': source,
        'presets': presets,
        'error': '' if presets else 'sdk_check_presets_unavailable',
    })


@app.get('/api/package-log-presets')
def get_package_log_presets():
    refresh_requested = request.args.get("refresh", "").strip().lower() in {"1", "true", "yes"}
    presets, source = _fetch_package_log_presets(force_remote=refresh_requested)
    return jsonify({
        'ok': bool(presets),
        'source': source,
        'presets': presets,
        'error': '' if presets else 'package_log_presets_unavailable',
    })


@app.post('/api/services-checker/start')
def start_services_checker():
    try:
        url = _start_services_checker()
        return jsonify({'ok': True, 'url': url})
    except Exception as exc:
        logging.exception("Services Checker start failed")
        return jsonify({'ok': False, 'error': str(exc)}), 500


@app.get('/api/services-checker/host')
def get_services_checker_host():
    return jsonify({'ok': True, **_services_checker_host_status()})


@app.post('/api/services-checker/host')
def replace_services_checker_host():
    upload = request.files.get('host_file')
    if not upload or not upload.filename:
        return jsonify({'ok': False, 'error': 'host_file_required'}), 400
    try:
        target = _save_services_checker_host(upload)
        return jsonify({
            'ok': True,
            'filename': os.path.basename(target),
            **_services_checker_host_status(),
        })
    except Exception as exc:
        logging.exception("Services Checker host file save failed")
        return jsonify({'ok': False, 'error': str(exc)}), 400


@app.post('/api/services-checker/reload')
def reload_services_checker():
    try:
        url, restarted = _reload_services_checker()
        return jsonify({'ok': True, 'url': url, 'restarted': restarted})
    except Exception as exc:
        logging.exception("Services Checker reload failed")
        return jsonify({'ok': False, 'error': str(exc)}), 500


@app.get('/api/profiles')
def get_profiles():
    return jsonify(_profile_payload())


@app.post('/api/profiles/select')
def select_profile():
    data = request.get_json(silent=True) or {}
    profile_name = data.get('profile_name', '')
    if not profile_name:
        return jsonify({'ok': False, 'error': 'profile_name_required'}), 400
    try:
        if not _set_active_profile(profile_name):
            return jsonify({'ok': False, 'error': 'profile_not_found'}), 404
        socketio.emit('update_default_ad_events', _default_ad_event_payload())
        _emit_profile_runtime_refresh()
    except Exception as e:
        return jsonify({'ok': False, 'error': str(e)}), 400
    return jsonify({'ok': True, **_profile_payload()})


@app.post('/api/profiles/reload')
def reload_profile():
    if active_profile_name:
        _set_active_profile(active_profile_name)
    else:
        _set_active_profile()
    socketio.emit('update_default_ad_events', _default_ad_event_payload())
    _emit_profile_runtime_refresh()
    return jsonify({'ok': True, **_profile_payload()})


@app.post('/api/profiles/import')
def import_profile():
    upload = request.files.get('profile_file')
    if not upload or not upload.filename:
        return jsonify({'ok': False, 'error': 'profile_file_required'}), 400
    try:
        filename = _sanitize_profile_filename(upload.filename)
        target = os.path.join(PROFILE_DIR, filename)
        os.makedirs(PROFILE_DIR, exist_ok=True)
        upload.save(target)
        _set_active_profile(filename)
        socketio.emit('update_default_ad_events', _default_ad_event_payload())
        _emit_profile_runtime_refresh()
        return jsonify({'ok': True, **_profile_payload()})
    except Exception as e:
        return jsonify({'ok': False, 'error': str(e)}), 400


@app.post('/api/ipa/inspect')
def inspect_ipa():
    upload = request.files.get('ipa_file')
    if not upload or not upload.filename:
        return jsonify({'ok': False, 'error': 'ipa_file_required'}), 400
    tmp_path = None
    try:
        filename = _sanitize_ipa_filename(upload.filename)
        preset_name = str(request.form.get('preset_name') or '').strip()
        os.makedirs(PROFILE_DIR, exist_ok=True)
        with tempfile.NamedTemporaryFile(prefix="eventinspector_ipa_", suffix=".ipa", delete=False) as tmp:
            tmp_path = tmp.name
            upload.save(tmp_path)
        ipa_info = _extract_brightsdk_version_from_ipa(tmp_path)
        presets = _load_sdk_check_presets()
        bright_compare = _compare_bright_skad_preset(
            ipa_info.get('brightsdk_version'),
            ipa_info.get('skadnetwork_identifiers') or [],
            preset_name=preset_name,
            preset=presets.get(preset_name),
        )
        return jsonify({
            'ok': True,
            'filename': filename,
            'app_name': ipa_info.get('app_name') or 'Not Found',
            'brightsdk_version': ipa_info.get('brightsdk_version') or 'Not Found',
            'skadnetwork_identifiers': ipa_info.get('skadnetwork_identifiers') or [],
            'bright_compare': bright_compare,
        })
    except Exception as e:
        return jsonify({'ok': False, 'error': str(e)}), 400
    finally:
        if tmp_path and os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except Exception:
                pass


@app.post('/api/profiles/open-folder')
def open_profile_folder():
    try:
        os.makedirs(PROFILE_DIR, exist_ok=True)
        if sys.platform == 'darwin':
            subprocess.Popen(['open', PROFILE_DIR])
        elif sys.platform.startswith('win'):
            os.startfile(PROFILE_DIR)
        else:
            subprocess.Popen(['xdg-open', PROFILE_DIR])
        return jsonify({'ok': True, 'profile_dir': PROFILE_DIR})
    except Exception as e:
        return jsonify({'ok': False, 'error': str(e)}), 400

@app.post('/check_update')
def check_update():
    try:
        remote_update = _load_remote_update_module()
    except Exception as e:
        return jsonify({'ok': False, 'status': 'error', 'error': f'updater_unavailable: {e}'})
    try:
        result = remote_update.check_for_updates()
        return jsonify(result)
    except Exception as e:
        return jsonify({'ok': False, 'status': 'error', 'error': str(e)})


@app.post('/clear_update_cache')
def clear_update_cache():
    try:
        remote_update = _load_remote_update_module()
    except Exception as e:
        return jsonify({'ok': False, 'error': f'updater_unavailable: {e}'})
    try:
        remote_update.clear_update_cache(include_all_channels=True)
        return jsonify({'ok': True})
    except Exception as e:
        return jsonify({'ok': False, 'error': str(e)})


# Waits (up to 30 s) for the old app process ($1) to exit, then opens the bundle ($2).
# For a moment after the exit macOS still lists the old app as running: `open` then
# talks to the dead process and fails (-600), so open again until the app is up.
MACOS_RELAUNCH_SCRIPT = (
    'i=0; while kill -0 "$1" 2>/dev/null && [ "$i" -lt 300 ]; do sleep 0.1; i=$((i+1)); done; '
    'i=0; while [ "$i" -lt 10 ]; do sleep 0.5; '
    'if /usr/bin/open -a "$2"; then sleep 1; '
    'case "$(/bin/ps -axo command=)" in *"$2/Contents/MacOS/"*) exit 0;; esac; fi; '
    'i=$((i+1)); done; exit 1'
)


def _macos_app_bundle(executable):
    """The .app bundle that holds a frozen macOS executable, or "" elsewhere."""
    marker = ".app/Contents/MacOS/"
    executable = str(executable or "")
    if sys.platform != "darwin" or marker not in executable:
        return ""
    return executable.split(marker, 1)[0] + ".app"


@app.post('/restart_app')
def restart_app():
    cmd = os.getenv('EVENTINSPECTOR_RESTART_CMD')
    args = os.getenv('EVENTINSPECTOR_RESTART_ARGS', '')
    if not cmd:
        # ``python -c 'import Log_checker; run_server(...)'`` is the supported
        # local test mode and has no desktop process to relaunch. Reset the
        # runtime instead of returning an error that the UI cannot act on.
        _clear_default_ad_event_history()
        _reset_runtime_for_platform_switch()
        return jsonify({'ok': True, 'mode': 'local_runtime_reset'})
    _clear_default_ad_event_history()
    argv = [cmd]
    if args:
        argv.append(args)
    try:
        bundle = _macos_app_bundle(cmd)
        if bundle:
            # A GUI app started straight from this dying process opens a window
            # that never takes clicks on macOS.  Let LaunchServices start the
            # bundle once this process is gone, like a normal double-click.
            subprocess.Popen(
                ["/bin/sh", "-c", MACOS_RELAUNCH_SCRIPT, "eventinspector-relaunch", str(os.getpid()), bundle],
                start_new_session=True,
                stdin=subprocess.DEVNULL,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
            )
        else:
            subprocess.Popen(argv, creationflags=creation_flags)
    except Exception as e:
        return jsonify({'ok': False, 'error': str(e)})
    os._exit(0)


def _package_session_platform_resolver():
    """Return f(package_id, stored_platform) -> 'android' | 'ios'.

    Sessions saved before the platform column existed are matched against
    the project list (read only); otherwise an id with a dot is an Android
    package and one without is an iOS bundle search name.
    """
    android_ids, ios_ids = set(), set()
    for project in _load_package_log_presets() or []:
        if isinstance(project, dict):
            if (project.get("android") or {}).get("id"):
                android_ids.add(str(project["android"]["id"]).strip().lower())
            if (project.get("ios") or {}).get("id"):
                ios_ids.add(str(project["ios"]["id"]).strip().lower())

    def resolve(package_id, stored=None):
        if stored in ("android", "ios"):
            return stored
        key = str(package_id or "").strip().lower()
        if key in ios_ids and key not in android_ids:
            return "ios"
        if key in android_ids:
            return "android"
        return "android" if "." in key else "ios"

    return resolve


def _package_session_platform(conn, session_id):
    row = conn.execute("SELECT package_id, platform FROM package_log_sessions WHERE id = ?", (session_id,)).fetchone()
    if not row:
        return None
    return _package_session_platform_resolver()(row["package_id"], row["platform"])


@app.get('/api/package-log/sessions')
def package_log_sessions_api():
    """Saved sessions, newest first, with paging.

    Row counts come from package_log_sessions.row_count; only sessions not
    backfilled yet fall back to counting their rows.
    """
    limit = max(1, min(request.args.get('limit', default=500, type=int) or 500, 1000))
    offset = max(request.args.get('offset', default=0, type=int) or 0, 0)
    platform_filter = (request.args.get('platform') or '').strip().lower()
    if platform_filter not in ('', 'android', 'ios'):
        return jsonify({"ok": False, "error": "invalid_platform"}), 400
    resolve_platform = _package_session_platform_resolver()
    conn = _get_package_db_connection()
    try:
        # The platform of older sessions is resolved in Python, so filter
        # on ids first, then page and count rows only for that page.
        candidates = [
            row["id"]
            for row in conn.execute("SELECT id, package_id, platform FROM package_log_sessions ORDER BY id DESC")
            if not platform_filter or resolve_platform(row["package_id"], row["platform"]) == platform_filter
        ]
        total = len(candidates)
        page_ids = candidates[offset:offset + limit]
        rows = []
        if page_ids:
            marks = ",".join("?" * len(page_ids))
            rows = conn.execute(
                f"""
                SELECT s.id, s.package_id, s.started_at, s.ended_at, s.status, s.platform,
                       CASE WHEN s.row_count IS NULL
                            THEN (SELECT COUNT(*) FROM package_log_entries e WHERE e.session_id = s.id)
                            ELSE s.row_count END AS row_count
                FROM package_log_sessions s
                WHERE s.id IN ({marks})
                ORDER BY s.id DESC
                """,
                page_ids,
            ).fetchall()
        sessions = []
        for row in rows:
            started_label = time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(row["started_at"])) if row["started_at"] else ""
            sessions.append({
                "id": row["id"],
                "package_id": row["package_id"],
                "started_at": row["started_at"],
                "ended_at": row["ended_at"],
                "started_label": started_label,
                "status": row["status"],
                "platform": resolve_platform(row["package_id"], row["platform"]),
                "row_count": row["row_count"] or 0,
            })
        return jsonify({
            "ok": True,
            "sessions": sessions,
            "total": total,
            "offset": offset,
            "limit": limit,
            "has_more": offset + len(sessions) < total,
        })
    finally:
        conn.close()


@app.get('/api/package-log/maintenance')
def package_log_maintenance_api():
    """Size, retention preview and Compact state for the History view."""
    cfg = _load_package_log_retention()
    conn = _get_package_db_connection()
    try:
        plan = _package_log_retention_plan(conn, cfg)
        has_seq_index = bool(conn.execute(
            "SELECT 1 FROM sqlite_master WHERE type = 'index' AND name = 'idx_package_log_entries_session_seq'"
        ).fetchone())
    finally:
        conn.close()
    with lock:
        capturing = bool(target_package_name)
    oldest = min((item["started_at"] for item in plan["sessions"]), default=None)
    return jsonify({
        "ok": True,
        "usage": plan["usage"],
        "total_sessions": plan["total_sessions"],
        "total_rows": plan["total_rows"],
        "policy": {key: cfg[key] for key in ("days", "max_bytes", "confirmed")},
        "cleanup": {
            "sessions": len(plan["sessions"]),
            "rows": plan["rows"],
            "estimated_bytes": plan["estimated_bytes"],
            "by_age": sum(1 for item in plan["sessions"] if item["reason"] == "age"),
            "by_size": sum(1 for item in plan["sessions"] if item["reason"] == "size"),
            "oldest_label": time.strftime("%Y-%m-%d", time.localtime(oldest)) if oldest else "",
        },
        "has_seq_index": has_seq_index,
        "capturing": capturing,
    })


@app.post('/api/package-log/retention/apply')
def package_log_retention_apply_api():
    """Delete sessions per the retention policy.  Requires explicit confirm."""
    payload = request.get_json(silent=True) or {}
    if not payload.get("confirm"):
        return jsonify({"ok": False, "error": "confirmation_required"}), 400
    result = _apply_package_log_retention(confirmed_by_user=True)
    return jsonify(result), (200 if result.get("ok") else 400)


@app.post('/api/package-log/compact')
def package_log_compact_api():
    """Rebuild the history file (VACUUM) and add the scroll-back index.

    VACUUM locks the database for its whole run, so it is refused while a
    capture is writing.
    """
    payload = request.get_json(silent=True) or {}
    if not payload.get("confirm"):
        return jsonify({"ok": False, "error": "confirmation_required"}), 400
    with lock:
        if target_package_name:
            return jsonify({"ok": False, "error": "capture_running"}), 409
    conn = _get_package_db_connection()
    try:
        before = _package_log_db_usage(conn)
        started = time.time()
        conn.execute(PACKAGE_LOG_SEQ_INDEX_SQL)
        conn.commit()
        conn.execute("VACUUM")
        conn.execute("PRAGMA wal_checkpoint(TRUNCATE)")
        after = _package_log_db_usage(conn)
    finally:
        conn.close()
    return jsonify({"ok": True, "before": before, "after": after, "seconds": round(time.time() - started, 1)})


@app.get('/api/package-log/logs')
def package_log_rows_api():
    session_id = request.args.get('session_id', type=int)
    keyword1 = (request.args.get('q1') or request.args.get('q') or '').strip().lower()
    keyword2 = (request.args.get('q2') or '').strip().lower()
    keyword3 = (request.args.get('q4') or '').strip().lower()
    tag_keyword = (request.args.get('q3') or '').strip().lower()
    quick_filter_id = (request.args.get('qf') or '').strip()
    quick_platform = (request.args.get('qp') or '').strip()
    offset = max(request.args.get('offset', default=0, type=int) or 0, 0)
    limit = request.args.get('limit', default=2000, type=int) or 2000
    limit = max(1, min(limit, 5000))
    if not session_id:
        return jsonify({"ok": False, "error": "session_id_required"}), 400
    conn = _get_package_db_connection()
    try:
        base_where = """
            FROM package_log_entries
            WHERE session_id = ?
        """
        params = [session_id]

        def search_clause():
            return """
              AND (
                lower(coalesce(raw_log, '')) LIKE ?
                OR lower(coalesce(message, '')) LIKE ?
                OR lower(coalesce(tag, '')) LIKE ?
                OR lower(coalesce(device_name, '')) LIKE ?
              )
            """

        def tag_search_clause():
            return """
              AND lower(coalesce(tag, '')) LIKE ?
            """

        if keyword1:
            base_where += search_clause()
            like1 = f"%{keyword1}%"
            params.extend([like1, like1, like1, like1])
        if keyword2:
            base_where += search_clause()
            like2 = f"%{keyword2}%"
            params.extend([like2, like2, like2, like2])
        if keyword3:
            base_where += search_clause()
            like3 = f"%{keyword3}%"
            params.extend([like3, like3, like3, like3])
        if tag_keyword:
            base_where += tag_search_clause()
            params.append(f"%{tag_keyword}%")
        if quick_filter_id:
            quick_clause, quick_params = _package_quick_filter_sql(quick_filter_id, _package_session_platform(conn, session_id) or quick_platform)
            if quick_clause is None:
                return jsonify({"ok": False, "error": "unknown_quick_filter"}), 400
            base_where += quick_clause
            params.extend(quick_params)

        total_rows = conn.execute(f"SELECT COUNT(*) AS c {base_where}", params).fetchone()["c"] or 0
        sql = f"""
            SELECT time_display, device_id, device_name, tag, message, raw_log
            {base_where}
            ORDER BY id ASC
            LIMIT ? OFFSET ?
        """
        # Recorded Log reads a session from its first row: page 1 is the
        # oldest rows and each next page (scroll / Load More) is newer.
        query_params = params + [limit, offset]
        rows = conn.execute(sql, query_params).fetchall()
        loaded_count = offset + len(rows)
        return jsonify({
            "ok": True,
            "session_id": session_id,
            "rows": [dict(r) for r in rows],
            "offset": offset,
            "limit": limit,
            "total_rows": total_rows,
            "has_more": loaded_count < total_rows,
        })
    finally:
        conn.close()


@app.post('/api/package-log/clear')
def package_log_clear_api():
    payload = request.get_json(silent=True) or {}
    if not payload.get("clear_all"):
        return jsonify({"ok": False, "error": "confirmation_required"}), 400
    conn = _get_package_db_connection()
    try:
        session_count = conn.execute("SELECT COUNT(*) AS c FROM package_log_sessions").fetchone()["c"] or 0
        row_count = conn.execute("SELECT COUNT(*) AS c FROM package_log_entries").fetchone()["c"] or 0
        conn.execute("DELETE FROM package_log_entries")
        conn.execute("DELETE FROM package_log_sessions")
        conn.commit()
        try:
            conn.execute("VACUUM")
        except Exception:
            pass
        return jsonify({
            "ok": True,
            "deleted_sessions": session_count,
            "deleted_rows": row_count,
        })
    finally:
        conn.close()


@app.get('/api/package-log/raw')
def package_log_raw_api():
    """Return the raw record of one live row (the UI receives message only)."""
    seq = request.args.get('seq', type=int)
    if not seq:
        return jsonify({"ok": False, "error": "seq_required"}), 400
    with lock:
        for row in reversed(package_log_cache):
            row_seq = row.get('seq', 0)
            if row_seq == seq:
                return jsonify({"ok": True, "seq": seq, "raw_log": row.get('log', ''), "source": "live"})
            if row_seq < seq:
                break
        session_id = active_package_log_session_id
    session_id = request.args.get('session_id', type=int) or session_id
    if not session_id:
        return jsonify({"ok": False, "error": "row_not_found"}), 404
    conn = _get_package_db_connection()
    try:
        row = conn.execute(
            "SELECT raw_log FROM package_log_entries WHERE session_id = ? AND seq = ? LIMIT 1",
            (session_id, seq),
        ).fetchone()
    finally:
        conn.close()
    if not row:
        return jsonify({"ok": False, "error": "row_not_found"}), 404
    return jsonify({"ok": True, "seq": seq, "raw_log": row["raw_log"] or "", "source": "history"})


@app.get('/api/package-log/older')
def package_log_older_rows_api():
    """Rows of the live session older than `before_seq`, oldest first.

    The UI calls this when the user scrolls above its in-memory store, so
    rows evicted from the live view stay reachable without leaving the tab.
    Within one session the writer inserts rows in seq order, so walking the
    (session_id, id) index backwards returns them newest first.
    """
    before_seq = request.args.get('before_seq', type=int)
    if not before_seq or before_seq <= 1:
        return jsonify({"ok": True, "rows": [], "has_more": False})
    limit = max(1, min(request.args.get('limit', default=2000, type=int) or 2000, 5000))
    session_id = request.args.get('session_id', type=int)
    if not session_id:
        with lock:
            session_id = active_package_log_session_id
    if not session_id:
        return jsonify({"ok": True, "rows": [], "has_more": False})
    conn = _get_package_db_connection()
    try:
        rows = conn.execute(
            """
            SELECT seq, time_display, device_id, device_name, level, tag, message, is_error
            FROM package_log_entries
            WHERE session_id = ? AND seq IS NOT NULL AND seq < ?
            ORDER BY id DESC
            LIMIT ?
            """,
            (session_id, before_seq, limit + 1),
        ).fetchall()
    finally:
        conn.close()
    has_more = len(rows) > limit
    rows = rows[:limit]
    rows.reverse()
    return jsonify({
        "ok": True,
        "session_id": session_id,
        "rows": [
            {
                "seq": row["seq"],
                "device_id": row["device_id"] or "",
                "device_name": row["device_name"] or "",
                "time": row["time_display"] or "",
                "time_display": row["time_display"] or "",
                "level": row["level"] or "",
                "tag": row["tag"] or "",
                "message": row["message"] or "",
                "pid": "",
                "tid": "",
                "is_error": bool(row["is_error"]),
            }
            for row in rows
        ],
        "has_more": has_more,
    })


@app.post('/api/package-log/export')
def package_log_export_api():
    payload = request.get_json(silent=True) or {}
    try:
        session_id = int(payload.get('session_id'))
    except Exception:
        return jsonify({"ok": False, "error": "session_id_required"}), 400

    keyword1 = str(payload.get('q1') or '').strip().lower()
    keyword2 = str(payload.get('q2') or '').strip().lower()
    keyword3 = str(payload.get('q4') or '').strip().lower()
    tag_keyword = str(payload.get('q3') or '').strip().lower()
    quick_filter_id = str(payload.get('qf') or '').strip()
    quick_platform = str(payload.get('qp') or '').strip()
    filtered_only = bool(payload.get('filtered_only', True))
    conn = _get_package_db_connection()
    try:
        session = conn.execute(
            "SELECT id, package_id, started_at FROM package_log_sessions WHERE id = ?",
            (session_id,),
        ).fetchone()
        if not session:
            return jsonify({"ok": False, "error": "session_not_found"}), 404

        sql = """
            SELECT raw_log, message
            FROM package_log_entries
            WHERE session_id = ?
        """
        params = [session_id]

        def search_clause():
            return """
              AND (
                lower(coalesce(raw_log, '')) LIKE ?
                OR lower(coalesce(message, '')) LIKE ?
                OR lower(coalesce(tag, '')) LIKE ?
                OR lower(coalesce(device_name, '')) LIKE ?
              )
            """

        def tag_search_clause():
            return """
              AND lower(coalesce(tag, '')) LIKE ?
            """

        if keyword1:
            like1 = f"%{keyword1}%"
            sql += search_clause()
            params.extend([like1, like1, like1, like1])
        if keyword2:
            like2 = f"%{keyword2}%"
            sql += search_clause()
            params.extend([like2, like2, like2, like2])
        if keyword3:
            like3 = f"%{keyword3}%"
            sql += search_clause()
            params.extend([like3, like3, like3, like3])
        if tag_keyword:
            sql += tag_search_clause()
            params.append(f"%{tag_keyword}%")
        if quick_filter_id and filtered_only:
            quick_clause, quick_params = _package_quick_filter_sql(quick_filter_id, _package_session_platform(conn, session_id) or quick_platform)
            if quick_clause is None:
                return jsonify({"ok": False, "error": "unknown_quick_filter"}), 400
            sql += quick_clause
            params.extend(quick_params)

        sql += " ORDER BY id ASC"
        rows = conn.execute(sql, params).fetchall()

        export_dir = _default_export_dir(os.path.join(_package_history_dir(), "exports"))
        started_at = session["started_at"] or time.time()
        started_label = time.strftime("%Y%m%d_%H%M%S", time.localtime(started_at))
        package_stub = re.sub(r'[^A-Za-z0-9._-]+', '_', session["package_id"] or f"session_{session_id}")
        suffix = "filtered" if filtered_only and (keyword1 or keyword2 or keyword3 or tag_keyword or quick_filter_id) else "full"
        filename = f"package_log_{session_id}_{package_stub}_{started_label}_{suffix}.log"
        path = os.path.join(export_dir, filename)

        chosen_path = None
        try:
            if webview and getattr(webview, "windows", None):
                selected = webview.windows[0].create_file_dialog(
                    webview.SAVE_DIALOG,
                    directory=export_dir,
                    save_filename=filename,
                    file_types=("Log files (*.log)", "All files (*.*)"),
                )
                if selected:
                    chosen_path = selected[0] if isinstance(selected, (list, tuple)) else selected
        except Exception:
            logging.exception("Package log save dialog failed")

        if chosen_path:
            path = chosen_path
        elif webview and getattr(webview, "windows", None):
            return jsonify({"ok": False, "cancelled": True, "session_id": session_id})

        with open(path, "w", encoding="utf-8") as f:
            for row in rows:
                text = row["raw_log"] or row["message"] or ""
                f.write(text.rstrip("\n"))
                f.write("\n")

        return jsonify({"ok": True, "path": path, "row_count": len(rows), "session_id": session_id})
    finally:
        conn.close()

# --- BACKEND LOGIC ---

def _normalize_load_ads_provider(value):
    provider = str(value or "").strip().lower()
    return provider or "Unknown"


def send_to_sheet(device_name, ad_source, ad_format, raw_log, log_type, provider="Unknown"):
    """Gửi data lên Google Sheet nếu đang bật Recording cho loại Log cụ thể"""
    state = recording_states.get(log_type)
    if state and state["is_recording"] and state["current_sheet"]:
        payload = {
            "sheet_name": state["current_sheet"], 
            "device_name": device_name, 
            "provider": _normalize_load_ads_provider(provider),
            "ad_source": ad_source, 
            "ad_format": ad_format, 
            "raw_log": raw_log
        }
        threading.Thread(
            target=lambda: requests.post(
                G_SHEET_URL,
                json=payload,
                timeout=(RECORD_SHEET_CONNECT_TIMEOUT_SEC, RECORD_SHEET_READ_TIMEOUT_SEC),
            ),
            daemon=True,
        ).start()


def _clean_record_sheet_name(response_text, fallback_name):
    """Keep a failed Apps Script HTML response out of the recording button label."""
    candidate = str(response_text or "").strip()
    if not candidate:
        return fallback_name

    # Some deployments return JSON, while the current sheet script returns a plain name.
    if candidate.startswith("{"):
        try:
            payload = json.loads(candidate)
        except (TypeError, ValueError):
            payload = None
        if isinstance(payload, dict):
            candidate = str(
                payload.get("sheet_name")
                or payload.get("name")
                or payload.get("result")
                or ""
            ).strip()

    # HTML means the deployment returned an error/login page, not a sheet name.
    if (
        not candidate
        or len(candidate) > 200
        or "<!doctype" in candidate[:200].lower()
        or "<html" in candidate[:200].lower()
        or "<head" in candidate[:200].lower()
    ):
        return fallback_name
    return candidate


def _create_record_sheet_in_background(tab_name, requested_name, request_id):
    try:
        response = requests.post(
            G_SHEET_URL,
            json={"action": "create_or_get_sheet", "sheet_name": requested_name},
            timeout=(RECORD_SHEET_CONNECT_TIMEOUT_SEC, RECORD_SHEET_READ_TIMEOUT_SEC),
        )
        if response.status_code >= 400:
            raise requests.RequestException(f"HTTP {response.status_code}")
        resolved_name = _clean_record_sheet_name(response.text, requested_name)
    except Exception as exc:
        resolved_name = requested_name
        logging.warning("Load Ads sheet setup failed; recording locally with %r: %s", requested_name, exc)

    state = recording_states.get(tab_name)
    if not state or not state.get("is_recording") or state.get("record_request_id") != request_id:
        return
    state["current_sheet"] = resolved_name
    socketio.emit("record_status", {
        "tab_name": tab_name,
        "is_recording": True,
        "current_sheet": resolved_name,
    })

def process_load_ads_unity_log(line, device_id):
    """Xử lý TrackingService ad_impression cho Tab Load Ads.

    Unity Android records historically used ``eventName`` + ``e`` while the
    iOS UnityFramework record uses ``EventName`` + ``params``. Both are the
    same TrackingService record format, so parse them through the shared event
    parser instead of making Load Ads depend on one JSON spelling.
    """
    # CHỈ XỬ LÝ NẾU ĐANG GHI (RECORDING)
    if not recording_states["LoadAds"]["is_recording"]:
        return

    if not TRACKING_SERVICE_EVENT_PATTERN.search(str(line or "")):
        return

    try:
        event_name, params, _json_string = find_and_parse_event(line)
        if event_name != "ad_impression" or not isinstance(params, dict):
            return

        # Keep the existing Load Ads columns while accepting both old Unity
        # names and the newer iOS TrackingService names. This is only field
        # extraction after the record has been parsed; record matching itself
        # is shared and does not depend on the ad parameter set.
        src = (
            params.get("ad_source")
            or params.get("ad_network")
            or params.get("network_name")
            or params.get("ad_platform")
        )
        fmt = params.get("ad_format")
        if params.get("mediation_ad_unit_name") == "MREC":
            fmt = "MREC"

        if not src or not fmt:
            return

        d_name = get_device_name(device_id)
        snapshot = None
        with lock:
            dedup_key = (device_id, str(src), str(fmt), "tracking")
            if dedup_key not in unique_load_ads and _accept_exact_record("load_ads", device_id, line, src, fmt, "tracking"):
                unique_load_ads.add(dedup_key)
                _live_table_append("load_ads", {
                    "device_id": device_id,
                    "device_name": d_name,
                    "ad_source": src,
                    "ad_format": fmt,
                    "raw_log": line.strip()
                })
                snapshot = True
        if snapshot is not None:
            send_to_sheet(d_name, src, fmt, line.strip(), "LoadAds")
    except Exception:
        pass


def _first_ios_max_field(pattern, text):
    match = pattern.search(text or "")
    if not match:
        return ""
    return next((value.strip() for value in match.groups() if value and value.strip()), "")


def _split_ios_max_log_records(raw_text):
    """Split a relay chunk at iOS syslog headers before MAX parses it.

    tidevice can return more than one physical syslog record in a single
    stdout chunk.  MAX viewability payloads are multiline, so parsing the
    whole chunk as one record leaks the following SDK/postback lines into the
    preceding Load Ads row.
    """
    text = str(raw_text or "").replace("\r\n", "\n").replace("\r", "\n")
    if not text.strip():
        return []

    starts = [
        match.start()
        for match in re.finditer(rf"(?m)^{IOS_LOG_TIMESTAMP_PATTERN}\s+", text)
    ]
    if len(starts) <= 1:
        return [text.strip()]

    records = []
    if starts[0] > 0 and text[:starts[0]].strip():
        records.append(text[:starts[0]].strip())
    for index, start in enumerate(starts):
        end = starts[index + 1] if index + 1 < len(starts) else len(text)
        record = text[start:end].strip()
        if record:
            records.append(record)
    return records


def _ios_max_viewability_block_end(text):
    """Return the end of the MAX parameter dictionary, if it is complete."""
    closing_line = re.search(r"(?m)^\s*}\s*(?:\n|$)", str(text or ""))
    if closing_line:
        return closing_line.end()
    stripped = str(text or "").rstrip()
    if stripped.endswith("}"):
        return len(stripped)
    return None


def _process_ios_max_viewability_record(raw_record, device_id):
    raw_record = str(raw_record or "").strip()
    if not raw_record:
        return

    record_starts = bool(IOS_LOG_RECORD_START_PATTERN.match(raw_record))
    with lock:
        previous = incomplete_ios_max_load_ads_logs.get(device_id)
        starts_viewability = MAX_LOAD_ADS_VIEWABILITY_KEYWORD in raw_record

        # A timestamped record is a new syslog record, never a continuation
        # of the prior MAX dictionary. Drop an incomplete stale block instead
        # of attaching the next SDK/postback record to it.
        if record_starts and previous and not starts_viewability:
            previous = None
            incomplete_ios_max_load_ads_logs.pop(device_id, None)

        if starts_viewability:
            buffered = raw_record
        else:
            if not previous:
                return
            buffered = f"{previous}\n{raw_record}"

        block_end = _ios_max_viewability_block_end(buffered)
        if block_end is None:
            if len(buffered) <= 50000:
                incomplete_ios_max_load_ads_logs[device_id] = buffered
            else:
                incomplete_ios_max_load_ads_logs.pop(device_id, None)
            return
        buffered = buffered[:block_end].rstrip()
        incomplete_ios_max_load_ads_logs.pop(device_id, None)

    ad_format = _first_ios_max_field(MAX_LOAD_ADS_IOS_FORMAT_PATTERN, buffered).upper()
    ad_network = _first_ios_max_field(MAX_LOAD_ADS_IOS_NETWORK_PATTERN, buffered)
    if not ad_format or not ad_network:
        return

    d_name = get_ios_device_name(device_id)
    provider = "MAX"
    dedup_key = (device_id, provider.lower(), ad_network.casefold(), ad_format, "max_viewability")
    row = {
        "device_id": device_id,
        "device_name": d_name,
        "provider": provider,
        "ad_source": ad_network,
        "ad_network": ad_network,
        "ad_format": ad_format,
        "adapter_class": _first_ios_max_field(MAX_LOAD_ADS_IOS_ADAPTER_CLASS_PATTERN, buffered),
        "adapter_version": _first_ios_max_field(MAX_LOAD_ADS_IOS_ADAPTER_VERSION_PATTERN, buffered),
        "raw_log": buffered,
    }
    snapshot = None
    with lock:
        if dedup_key in unique_load_ads_ext:
            return
        if not _accept_exact_record("load_ads_ext", device_id, buffered, provider, ad_network, ad_format, "max_viewability"):
            return
        unique_load_ads_ext.add(dedup_key)
        _live_table_append("load_ads_ext", row)
        snapshot = True
    send_to_sheet(d_name, ad_network, ad_format, buffered, "LoadAdsExt", provider)


def _process_ios_max_viewability_log(line, device_id):
    """Collect MAX viewability dictionaries without absorbing later records."""
    for record in _split_ios_max_log_records(line):
        _process_ios_max_viewability_record(record, device_id)


def _process_ios_max_delegate_log(line, device_id):
    """Collect one-line MAX delegate callbacks used by iOS Load Ads."""
    raw_line = str(line or "").strip()
    if not raw_line or not any(keyword in raw_line for keyword in MAX_LOAD_ADS_IOS_DELEGATE_KEYWORDS):
        return

    format_match = MAX_LOAD_ADS_FORMAT_PATTERN.search(raw_line)
    network_match = MAX_LOAD_ADS_IOS_DELEGATE_NETWORK_PATTERN.search(raw_line)
    if not format_match or not network_match:
        return

    ad_format = format_match.group(1).strip().upper()
    ad_network = next(
        (value.strip() for value in network_match.groups() if value and value.strip()),
        "",
    )
    if not ad_format or not ad_network:
        return

    d_name = get_ios_device_name(device_id)
    provider = "MAX"
    dedup_key = (device_id, provider.lower(), ad_network.casefold(), ad_format, "max_delegate")
    snapshot = None
    with lock:
        if dedup_key in unique_load_ads_ext:
            return
        if not _accept_exact_record("load_ads_ext", device_id, raw_line, provider, ad_network, ad_format, "max_delegate"):
            return
        unique_load_ads_ext.add(dedup_key)
        _live_table_append("load_ads_ext", {
            "device_id": device_id,
            "device_name": d_name,
            "provider": provider,
            "ad_source": ad_network,
            "ad_network": ad_network,
            "ad_format": ad_format,
            "raw_log": raw_line,
        })
        snapshot = True
    send_to_sheet(d_name, ad_network, ad_format, raw_line, "LoadAdsExt", provider)


def process_load_ads_max_log(line, device_id):
    """Process MAX Load Ads callbacks for Android and multiline viewability logs for iOS."""
    # The visible Load Ads tab is backed by LoadAdsExt.  LoadAds is the
    # legacy hidden Unity table, so MAX rows must use the same state, cache,
    # socket event, and sheet target as the table users actually record.
    if not recording_states["LoadAdsExt"]["is_recording"]:
        if active_platform == "ios":
            with lock:
                incomplete_ios_max_load_ads_logs.pop(device_id, None)
        return

    if active_platform == "ios":
        _process_ios_max_delegate_log(line, device_id)
        _process_ios_max_viewability_log(line, device_id)
        return

    if active_platform != "android":
        return
    if MAX_LOAD_ADS_REVENUE_KEYWORD not in str(line or ""):
        return

    raw_line = str(line or "").strip()
    format_match = MAX_LOAD_ADS_FORMAT_PATTERN.search(raw_line)
    network_match = MAX_LOAD_ADS_NETWORK_PATTERN.search(raw_line)
    if not format_match or not network_match:
        return

    ad_format = format_match.group(1).strip().upper()
    ad_network = network_match.group(2).strip()
    if not ad_format or not ad_network:
        return

    d_name = get_device_name(device_id)
    provider = "MAX"
    dedup_key = (device_id, provider.lower(), ad_network.casefold(), ad_format, "max_revenue")
    snapshot = None
    with lock:
        if dedup_key in unique_load_ads_ext:
            return
        if not _accept_exact_record("load_ads_ext", device_id, raw_line, provider, ad_network, ad_format, "max_revenue"):
            return
        unique_load_ads_ext.add(dedup_key)
        _live_table_append("load_ads_ext", {
            "device_id": device_id,
            "device_name": d_name,
            "provider": provider,
            "ad_source": ad_network,
            "ad_network": ad_network,
            "ad_format": ad_format,
            "raw_log": raw_line,
        })
        snapshot = True
    send_to_sheet(d_name, ad_network, ad_format, raw_line, "LoadAdsExt", provider)

def _levelplay_load_ads_fields(line):
    """Ironsource provider, ad network and Load Ads format from a LevelPlay displayed callback."""
    match = LEVELPLAY_LOAD_ADS_DISPLAYED_PATTERN.search(str(line or ""))
    if not match:
        return None
    fields = {key.casefold(): value.strip() for key, value in LEVELPLAY_LOAD_ADS_FIELD_PATTERN.findall(match.group(1))}
    ad_network = fields.get("adnetwork", "")
    raw_format = fields.get("adformat", "")
    if not ad_network or ad_network.casefold() == "null" or not raw_format or raw_format.casefold() == "null":
        return None
    size = f'{fields.get("adsize", "")} {fields.get("adunitname", "")}'.casefold()
    if "medium_rectangle" in size or "300x250" in size or "mrec" in size:
        ad_format = "MREC"
    else:
        ad_format = LEVELPLAY_LOAD_ADS_FORMATS.get(raw_format.casefold(), raw_format.upper())
    return "ironsource", ad_network, ad_format


def process_load_ads_levelplay_log(line, device_id):
    """Load Ads rows from LevelPlay onAdDisplayed()/onBannerAdDisplayed() (provider Ironsource)."""
    if "AdDisplayed()" not in str(line or ""):
        return
    parsed = _levelplay_load_ads_fields(line)
    if not parsed:
        return
    provider, ad_network, ad_format = parsed
    raw_line = str(line).strip()
    d_name = get_ios_device_name(device_id) if active_platform == "ios" else get_device_name(device_id)
    snapshot = None
    with lock:
        dedup_key = (device_id, provider, ad_network, ad_format, "levelplay")
        if dedup_key not in unique_load_ads_ext and _accept_exact_record("load_ads_ext", device_id, raw_line, provider, ad_network, ad_format, "levelplay"):
            unique_load_ads_ext.add(dedup_key)
            _live_table_append("load_ads_ext", {
                "device_id": device_id,
                "device_name": d_name,
                "provider": provider,
                "ad_network": ad_network,
                "ad_format": ad_format,
                "raw_log": raw_line,
            })
            snapshot = True
    if snapshot is not None:
        send_to_sheet(d_name, ad_network, ad_format, raw_line, "LoadAdsExt", provider)


def process_load_ads_ext_log(line, device_id):
    """Xử lý log cho Tab 2: Load Ads Ext (AppMetrica AdRevenue)"""
    # CHỈ XỬ LÝ NẾU ĐANG GHI (RECORDING)
    if not recording_states["LoadAdsExt"]["is_recording"]:
        return

    # LevelPlay (Ironsource) displayed callbacks are an extra Load Ads source;
    # the AppMetrica rows below stay as they are.
    try:
        process_load_ads_levelplay_log(line, device_id)
    except Exception:
        logging.debug("LevelPlay Load Ads line skipped", exc_info=True)

    ios_payload_part = ""
    if active_platform == "ios":
        for keyword in IOS_LOAD_ADS_EXT_ADREVENUE_KEYWORDS:
            if keyword in line:
                ios_payload_part = line.split(keyword, 1)[1].strip()
                break
    if ios_payload_part:
        try:
            json_str, raw_log = _buffer_ios_load_ads_ext_payload(device_id, ios_payload_part, line)
            if not json_str:
                return
            data = _loads_adrevenue_json_payload(json_str)
            ad_revenue = data.get("adRevenue") if isinstance(data.get("adRevenue"), dict) else {}
            if not ad_revenue and isinstance(data, dict) and any(key in data for key in ("AdRevenueValue", "Currency", "AdNetwork", "Payload")):
                ad_revenue = data
            payload = ad_revenue.get("Payload") if isinstance(ad_revenue.get("Payload"), dict) else {}

            provider = _normalize_load_ads_provider(
                payload.get("ad_platform") or ad_revenue.get("ad_platform")
            )
            ad_network = ad_revenue.get("AdNetwork") or payload.get("ad_network")
            fmt = payload.get("ad_format") or ad_revenue.get("AdFormat") or ad_revenue.get("AdType")
            if fmt and str(fmt).strip().lower() == "mrec":
                fmt = "MREC"

            if ad_network and fmt:
                d_name = get_ios_device_name(device_id)
                snapshot = None
                with lock:
                    dedup_key = (device_id, provider, ad_network, fmt, "ios_metrica")
                    if dedup_key not in unique_load_ads_ext and _accept_exact_record("load_ads_ext", device_id, raw_log or line, provider, ad_network, fmt, "ios_metrica"):
                        unique_load_ads_ext.add(dedup_key)
                        _live_table_append("load_ads_ext", {
                            "device_id": device_id,
                            "device_name": d_name,
                            "provider": provider,
                            "ad_network": ad_network,
                            "ad_format": fmt,
                            "raw_log": raw_log or line.strip()
                        })
                        snapshot = True
                if snapshot is not None:
                    send_to_sheet(d_name, ad_network, fmt, raw_log or line.strip(), "LoadAdsExt", provider)
            return
        except:
            pass

    match = LOAD_ADS_EXT_ADREVENUE_PATTERN.search(line)
    if match:
        try:
            parsed = parse_appmetrica_adrevenue_text(f"AdRevenue{{{match.group(1)}}}") or {}
            payload = parsed.get("payload") if isinstance(parsed.get("payload"), dict) else {}

            provider = _normalize_load_ads_provider(
                payload.get("ad_platform") or parsed.get("ad_platform")
            )
            ad_network = parsed.get("adNetwork") or payload.get("ad_network")
            fmt = parsed.get("adType") or payload.get("ad_format")
            if fmt and str(fmt).strip().lower() == "mrec":
                fmt = "MREC"

            if ad_network and fmt:
                d_name = get_device_name(device_id)
                snapshot = None
                with lock:
                    dedup_key = (device_id, provider, ad_network, fmt, "metrica")
                    if dedup_key not in unique_load_ads_ext and _accept_exact_record("load_ads_ext", device_id, line, provider, ad_network, fmt, "metrica"):
                        unique_load_ads_ext.add(dedup_key)
                        _live_table_append("load_ads_ext", {
                            "device_id": device_id,
                            "device_name": d_name, 
                            "provider": provider,
                            "ad_network": ad_network,
                            "ad_format": fmt, 
                            "raw_log": line.strip()
                        })
                        snapshot = True
                if snapshot is not None:
                    # Gửi với type "LoadAdsExt"
                    send_to_sheet(d_name, ad_network, fmt, line.strip(), "LoadAdsExt", provider)
        except: pass

def _extract_event_json_candidate(text):
    """Extract one JSON object without counting braces inside string values."""
    raw_text = str(text or "")
    start = raw_text.find("{")
    if start >= 0:
        decoder = json.JSONDecoder()
        for candidate_text in (raw_text, _decode_ios_levelplay_json_text(raw_text)):
            candidate_start = candidate_text.find("{")
            if candidate_start < 0:
                continue
            try:
                parsed, end = decoder.raw_decode(candidate_text[candidate_start:])
                if isinstance(parsed, dict):
                    return candidate_text[candidate_start:candidate_start + end]
            except (TypeError, ValueError, json.JSONDecodeError):
                pass
    # Keep the existing Objective-C/plist-style fallback for callers that
    # receive a non-JSON diagnostic around the event payload.
    return extract_json_object_from_text(raw_text)


def _mapping_value_case_insensitive(data, *keys):
    if not isinstance(data, dict):
        return None
    normalized = {str(key).casefold(): value for key, value in data.items()}
    for key in keys:
        value = normalized.get(str(key).casefold())
        if value is not None:
            return value
    return None


def _parse_tracking_service_event(log_entry):
    """Parse both Android and iOS TrackingService event spellings."""
    text = str(log_entry or "")
    marker = TRACKING_SERVICE_EVENT_PATTERN.search(text)
    if not marker:
        return None, None, None

    after_keyword = text[marker.end():]
    json_str = _extract_event_json_candidate(after_keyword)
    candidates = []
    if json_str:
        candidates.extend([json_str, _decode_ios_levelplay_json_text(json_str)])
    raw_tail = after_keyword.strip()
    if raw_tail:
        candidates.extend([raw_tail, _decode_ios_levelplay_json_text(raw_tail)])

    data = None
    seen = set()
    for candidate in candidates:
        if not candidate or candidate in seen:
            continue
        seen.add(candidate)
        try:
            parsed = json.loads(candidate)
        except (TypeError, ValueError, json.JSONDecodeError):
            continue
        if isinstance(parsed, dict):
            data = parsed
            break

    if isinstance(data, dict):
        event_name = _mapping_value_case_insensitive(
            data, "eventName", "event_name", "name", "event"
        )
        params = _mapping_value_case_insensitive(data, "e", "params", "parameters")
        if isinstance(params, str):
            try:
                params = json.loads(params)
            except (TypeError, ValueError, json.JSONDecodeError):
                params = {}
        if not isinstance(params, dict):
            params = {}
        if event_name:
            event_name = str(event_name).strip()
            if event_name:
                wrapped = {
                    "eventName": event_name,
                    "e": params,
                    "source": "firebase",
                }
                return event_name, params, json.dumps(wrapped, ensure_ascii=False)

    # If the payload is malformed, keep the event visible as a FAILED/INFO
    # record instead of silently dropping it from every event tab. A line that
    # starts an unfinished JSON object is left for the iOS stream buffer.
    if not json_str and "{" not in after_keyword:
        name_match = re.search(
            r"[\"']?(?:eventname|event_name|name)[\"']?\s*(?:=|:)\s*[\"']([^\"']+)[\"']",
            after_keyword,
            re.IGNORECASE,
        )
        if name_match:
            event_name = name_match.group(1).strip()
            wrapped = {"eventName": event_name, "e": {}, "source": "firebase"}
            return event_name, {}, json.dumps(wrapped, ensure_ascii=False)

    return None, None, None


def find_and_parse_event(log_entry):
    """Parse TrackingService and AppMetrica regular event records."""
    event_name, params, json_string = _parse_tracking_service_event(log_entry)
    if event_name:
        return event_name, params, json_string

    match = METRICA_REGULAR_EVENT_PATTERN.search(str(log_entry or ""))
    if match:
        try:
            event_name = match.group(1)
            params = json.loads(match.group(2))
            if not isinstance(params, dict):
                params = {}
            wrapped = {
                "eventName": event_name,
                "e": params,
                "source": "appmetrica",
            }
            return event_name, params, json.dumps(wrapped, ensure_ascii=False)
        except (TypeError, ValueError, json.JSONDecodeError):
            pass
    return None, None, None


def _tracking_service_payload_fragment(raw_line):
    """Return the payload after a TrackingService marker, if present.

    Some iOS syslog relays hard-wrap a long TrackingService JSON message and
    repeat the complete syslog prefix on the continuation line.  The second
    line can therefore look like ``...TrackingService->Track: ode_game...``
    even though it is not a new event.  Keeping only the text after the
    repeated marker lets the stream reassembler join the JSON without
    inserting a newline into a split key/string.
    """
    text = str(raw_line or "").rstrip("\r\n")
    marker = TRACKING_SERVICE_EVENT_PATTERN.search(text)
    if not marker:
        return None
    # The separator after the colon is not part of the JSON.  Remove only
    # leading transport whitespace; the continuation itself is joined
    # byte-for-byte afterwards so split keys/strings remain intact.
    return text[marker.end():].lstrip().rstrip()


def _tracking_buffer_expects_continuation(buffered):
    """Tell whether a buffered JSON payload can still accept a fragment."""
    payload = _tracking_service_payload_fragment(buffered)
    if not payload:
        return False

    in_string = False
    escaped = False
    for char in payload:
        if escaped:
            escaped = False
            continue
        if char == "\\" and in_string:
            escaped = True
            continue
        if char == '"':
            in_string = not in_string

    # A wrap can happen in a JSON string (the user's ``"m`` example), after
    # a delimiter, or immediately after an object/array opener.  In all of
    # those states a repeated marker is more likely a continuation than a
    # new event, even when its fragment starts with ``{``.
    return in_string or payload.rstrip().endswith((":", ",", "[", "{"))


def _process_ios_event_stream_line(device_id, raw_line):
    """Return completed event records while buffering split iOS JSON lines."""
    text = str(raw_line or "").rstrip("\r\n")
    if not text.strip():
        return []

    completed = []
    with lock:
        buffered = incomplete_ios_event_logs.get(device_id, "")

    # A long iOS TrackingService line may be emitted as multiple timestamped
    # lines, each with the full ``TrackingService->Track:`` prefix repeated.
    # Try the payload-only concatenation before treating the timestamp as a
    # new syslog record.  This is important when the wrap occurs in the
    # middle of a JSON key, e.g. ``"m`` + ``ode_game"``.
    if buffered:
        fragment = _tracking_service_payload_fragment(text)
        if fragment is not None:
            joined = f"{buffered}{fragment}"
            joined_parsed = find_and_parse_event(joined)
            if joined_parsed[0]:
                with lock:
                    incomplete_ios_event_logs.pop(device_id, None)
                completed.append((joined, joined_parsed))
                return completed

            # A repeated marker followed by a non-object fragment is a
            # continuation of the buffered JSON. Keep it without a newline;
            # a newline could corrupt a split key or string value.
            if fragment and (
                not fragment.lstrip().startswith("{")
                or _tracking_buffer_expects_continuation(buffered)
            ):
                if len(joined) <= 200000:
                    with lock:
                        incomplete_ios_event_logs[device_id] = joined
                else:
                    with lock:
                        incomplete_ios_event_logs.pop(device_id, None)
                return completed

    # A timestamped line starts a new syslog record. Finish the previous
    # TrackingService record before considering this line independently.
    if buffered and IOS_LOG_RECORD_START_PATTERN.match(text.strip()):
        parsed = find_and_parse_event(buffered)
        if parsed[0]:
            completed.append((buffered, parsed))
        buffered = ""
        with lock:
            incomplete_ios_event_logs.pop(device_id, None)

    combined = f"{buffered}\n{text}" if buffered else text
    parsed = find_and_parse_event(combined)
    if parsed[0]:
        with lock:
            incomplete_ios_event_logs.pop(device_id, None)
        completed.append((combined, parsed))
        return completed

    if TRACKING_SERVICE_EVENT_PATTERN.search(combined):
        if len(combined) <= 200000:
            with lock:
                incomplete_ios_event_logs[device_id] = combined
        else:
            with lock:
                incomplete_ios_event_logs.pop(device_id, None)
    return completed


def _safe_runtime_call(label, callback, *args):
    """Run one log consumer without allowing it to kill the device reader."""
    try:
        return callback(*args)
    except Exception as exc:
        print(f"WARNING: {label} failed: {exc}")
        return None


def _dispatch_event_record(raw_log, device_id, parsed=None):
    """Send one parsed event to every relevant tab independently."""
    if parsed is None:
        parsed = _safe_runtime_call("event parser", find_and_parse_event, raw_log)
    if not parsed:
        parsed = (None, None, None)
    event_name, params, json_string = parsed
    if event_name:
        # Each tab is isolated deliberately. A malformed profile/filter or a
        # transient formatter error must not stop the shared device stream.
        _safe_runtime_call(
            "callback/ad-event consumer",
            process_callback_and_ad_event_log,
            raw_log,
            device_id,
            event_name,
            params,
            json_string,
        )
        _safe_runtime_call(
            "default-ad-event consumer",
            _record_default_ad_event_hit,
            event_name,
            params,
            device_id,
        )
        _safe_runtime_call(
            "validator consumer",
            process_event_validator_log,
            event_name,
            params,
            json_string,
            raw_log,
            device_id,
        )
        _safe_runtime_call(
            "specific-event consumer",
            cache_specific_event_log,
            event_name,
            params,
            json_string,
            raw_log,
            device_id,
        )
    else:
        _safe_runtime_call("callback consumer", process_callback_and_ad_event_log, raw_log, device_id)


def _dispatch_android_event_record(raw_log, device_id, parsed=None):
    """Dispatch one complete Android record to Load Ads and event tabs."""
    # Load Ads/Unity historically parsed the physical adb line itself.  Keep
    # that behavior for normal records, but also feed it the reconstructed
    # record when logcat wrapped a long TrackingService JSON payload.
    _safe_runtime_call("Android Load Ads/Unity event", process_load_ads_unity_log, raw_log, device_id)
    _dispatch_event_record(raw_log, device_id, parsed)


def _process_android_event_stream_line(device_id, raw_line):
    """Reassemble wrapped Android TrackingService records before dispatch.

    ``adb logcat`` normally returns one message per line, but Unity can emit a
    long JSON message that the relay exposes as several physical lines.  The
    old per-line parser silently discarded every fragment.  Only records that
    contain the TrackingService marker are buffered; ordinary callbacks keep
    their existing one-line behavior.
    """
    text = str(raw_line or "").rstrip("\r\n")
    if not text.strip():
        return

    with lock:
        buffered = incomplete_android_event_logs.get(device_id, "")

    # A new timestamp starts a new logcat record.  Flush a completed previous
    # record before handling the new one; never merge unrelated log messages.
    if buffered and ANDROID_LOG_RECORD_START_PATTERN.match(text.strip()):
        parsed = find_and_parse_event(buffered)
        if parsed[0]:
            _dispatch_android_event_record(buffered, device_id, parsed)
        buffered = ""
        with lock:
            incomplete_android_event_logs.pop(device_id, None)

    combined = f"{buffered}\n{text}" if buffered else text
    parsed = find_and_parse_event(combined)
    if parsed[0]:
        with lock:
            incomplete_android_event_logs.pop(device_id, None)
        _dispatch_android_event_record(combined, device_id, parsed)
        return

    if TRACKING_SERVICE_EVENT_PATTERN.search(combined):
        if len(combined) <= 200000:
            with lock:
                incomplete_android_event_logs[device_id] = combined
        else:
            with lock:
                incomplete_android_event_logs.pop(device_id, None)
        return

    _dispatch_event_record(text, device_id)


def _flush_android_event_log_buffer(device_id):
    """Dispatch a final complete Android event before a reader is replaced."""
    with lock:
        buffered = incomplete_android_event_logs.pop(device_id, "")
    if not buffered:
        return
    parsed = _safe_runtime_call("Android final event parser", find_and_parse_event, buffered)
    if parsed and parsed[0]:
        _dispatch_android_event_record(buffered, device_id, parsed)


def _process_android_runtime_line(line, device_id):
    """Process one Android logcat line without coupling tab consumers."""
    _safe_runtime_call("Android Load Ads/MAX", process_load_ads_max_log, line, device_id)
    _safe_runtime_call("Android Load Ads Ext", process_load_ads_ext_log, line, device_id)
    _safe_runtime_call("Android SDK Check", _process_sdk_check_line, line, device_id)
    _safe_runtime_call("Android AdRevenue", process_adrevenue_log, line, device_id)
    _safe_runtime_call("Android Price Rotation", process_price_rotation_log, line, device_id)
    _safe_runtime_call("Android Installation ID", process_installation_id_log, line, device_id)
    _process_android_event_stream_line(device_id, line)


def _process_ios_runtime_line(raw_line, device_id):
    """Process one iOS physical line and complete buffered event records."""
    line = str(raw_line or "")
    if not line:
        return

    _begin_ios_log_line(device_id)
    _safe_runtime_call("iOS Load Ads/MAX", process_load_ads_max_log, line, device_id)
    _safe_runtime_call("iOS Load Ads/Unity", process_load_ads_unity_log, line, device_id)
    _safe_runtime_call("iOS Load Ads Ext", process_load_ads_ext_log, line, device_id)
    _safe_runtime_call("iOS AdRevenue", process_adrevenue_log, line, device_id)
    _safe_runtime_call("iOS Price Rotation", process_price_rotation_log, line, device_id)
    _safe_runtime_call("iOS SDK Check", _process_sdk_check_line, line, device_id)

    with lock:
        had_buffer = bool(incomplete_ios_event_logs.get(device_id))
    is_record_start = bool(IOS_LOG_RECORD_START_PATTERN.match(line.strip()))
    is_tracking_line = bool(TRACKING_SERVICE_EVENT_PATTERN.search(line))
    completed = _safe_runtime_call(
        "iOS event stream parser",
        _process_ios_event_stream_line,
        device_id,
        line,
    ) or []

    for event_raw, parsed in completed:
        _dispatch_event_record(event_raw, device_id, parsed)

    # A non-TrackingService line is independent unless it was a continuation
    # of the buffered TrackingService JSON. This also keeps AppMetrica regular
    # events and ordinary callbacks flowing through the normal dispatcher.
    continuation = had_buffer and not is_record_start
    if not is_tracking_line and not continuation:
        current_parsed = _safe_runtime_call("iOS current-event parser", find_and_parse_event, line)
        current_was_completed = any(
            str(event_raw or "").strip() == line.strip()
            for event_raw, _parsed in completed
        )
        if not current_was_completed:
            _dispatch_event_record(line, device_id, current_parsed)


def _flush_ios_event_log_buffer(device_id):
    """Dispatch a final buffered iOS event when a reader is replaced/stopped."""
    with lock:
        buffered = incomplete_ios_event_logs.pop(device_id, "")
    if not buffered:
        return
    parsed = _safe_runtime_call("iOS final event parser", find_and_parse_event, buffered)
    if parsed and parsed[0]:
        _dispatch_event_record(buffered, device_id, parsed)

def _json_object_is_open(text):
    """True when the first JSON object in text starts but never closes (a cut log)."""
    text = _decode_ios_levelplay_json_text(text)
    start = text.find("{")
    if start < 0:
        return False
    depth, in_string, escaped = 0, False, False
    for ch in text[start:]:
        if in_string:
            if escaped:
                escaped = False
            elif ch == "\\":
                escaped = True
            elif ch == '"':
                in_string = False
        elif ch == '"':
            in_string = True
        elif ch == "{":
            depth += 1
        elif ch == "}":
            depth -= 1
            if depth == 0:
                return False
    return True


def _split_inplayads_line(log_entry, keyword, default_name):
    """Return (method, prefix, payload) for "[InPlayAds,...] Service->Method: payload"."""
    after_keyword = log_entry.split(keyword, 1)[1]
    if "->" in after_keyword:
        method = after_keyword.split("->", 1)[1].split(":", 1)[0].strip()
    else:
        method = after_keyword.split(":", 1)[0].strip() or default_name
    arrow = after_keyword.find("->")
    colon = after_keyword.find(":", arrow + 2 if arrow >= 0 else 0)
    if colon < 0:
        return method, after_keyword.strip(), ""
    return method, after_keyword[:colon + 1].strip(), after_keyword[colon + 1:].strip()


def _emit_inplayads_row(device_id, callback_type, method, payload, raw_log):
    json_str = extract_json_object_from_text(payload)
    details = "N/A"
    json_data_for_log = "{}"
    if json_str:
        # iOS syslog writes \" as \134"; the shared parser decodes it.
        data = _parse_callback_json_payload(json_str)
        if data is not None:
            data = _expand_json_string_values(data)
            details = format_json_html(data)
            json_data_for_log = json.dumps(data, ensure_ascii=False)
        else:
            details = f'<div class="text-xs font-mono break-all text-red-600">JSON Parse Error</div><div class="text-xs font-mono break-all">{html.escape(json_str)}</div>'
    _append_callback_ad_row({
        "device_id": device_id,
        "device_name": get_device_name(device_id),
        "type": callback_type,
        "event_name": method,
        "details": details,
        "raw_log": raw_log,
        "json_data": json_data_for_log,
    })


def _flush_inplayads_pending(pending):
    _emit_inplayads_row(pending["device_id"], pending["callback_type"], pending["method"],
                        pending["payload"], "\n".join(pending["raw_lines"]))


def _flush_stale_inplayads_log(device_id):
    """Emit a held split line whose continuation never came."""
    with lock:
        pending = incomplete_inplayads_logs.get(device_id)
        if not pending or time.time() - pending["started"] < INPLAYADS_JOIN_MAX_WAIT_SECONDS:
            return
        incomplete_inplayads_logs.pop(device_id, None)
    _flush_inplayads_pending(pending)


def _process_inplayads_callback_line(log_entry, device_id, keyword, callback_type, default_name):
    """One Callback row per InPlayAds record; a JSON cut over several lines is joined first.

    Each continuation repeats the "[InPlayAds,...] Service->Method:" prefix, which
    is dropped before joining.  Every source line stays in the row's raw log.
    """
    method, prefix, payload = _split_inplayads_line(log_entry, keyword, default_name)
    raw_line = log_entry.strip()
    flush = None
    with lock:
        pending = incomplete_inplayads_logs.get(device_id)
        if pending and pending["keyword"] == keyword and pending["prefix"] == prefix:
            pending["payload"] += payload
            pending["raw_lines"].append(raw_line)
            if _json_object_is_open(pending["payload"]) and len(pending["raw_lines"]) < INPLAYADS_JOIN_MAX_LINES:
                return
            incomplete_inplayads_logs.pop(device_id, None)
            flush, pending = pending, None
        elif pending:
            # Another record started: keep the cut one as it is.
            incomplete_inplayads_logs.pop(device_id, None)
        if flush is None and payload.startswith("{") and _json_object_is_open(payload):
            incomplete_inplayads_logs[device_id] = {
                "device_id": device_id, "keyword": keyword, "prefix": prefix,
                "callback_type": callback_type, "method": method, "payload": payload,
                "raw_lines": [raw_line], "started": time.time(),
            }
            new_record_held = True
        else:
            new_record_held = False
    if flush is not None:
        _flush_inplayads_pending(flush)
        return
    if pending:
        _flush_inplayads_pending(pending)
    if not new_record_held:
        _emit_inplayads_row(device_id, callback_type, method, payload, raw_line)


def process_callback_and_ad_event_log(log_entry, device_id, event_name=None, actual_params=None, json_string=None):
    global incomplete_impression_logs
    if is_paused: return

    # --- 0. Process iOS LevelPlay callbacks ---
    ios_callback_key = next((key for key in IOS_LEVELPLAY_CALLBACK_KEYS if key in log_entry), "")
    if ios_callback_key:
        display_name = IOS_LEVELPLAY_CALLBACK_KEYS.get(ios_callback_key, ios_callback_key)
        after_keyword = log_entry.split(ios_callback_key, 1)[1].strip()
        json_str = extract_json_object_from_text(after_keyword)
        details = "Callback fired"
        json_data_for_log = "{}"
        if json_str:
            data = _parse_callback_json_payload(json_str)
            if data is not None:
                fallback_format = ""
                if "[Ad,LevelPlay,Banner]" in ios_callback_key:
                    fallback_format = "banner"
                elif "[Ad,LevelPlay,Mrec" in ios_callback_key:
                    fallback_format = "mrec"
                if "_OnImpressionDataReady" in ios_callback_key or "_OnLevelPlayImpressionDataReadyEvent" in ios_callback_key:
                    display_name = _levelplay_impression_event_name(data, fallback_format)
                details = format_json_html(data)
                json_data_for_log = json.dumps(data, ensure_ascii=False)
            else:
                details = f'<div class="text-xs font-mono break-all text-red-600">JSON Parse Error</div><div class="text-xs font-mono break-all">{html.escape(json_str)}</div>'
        elif after_keyword:
            details = f'<div class="text-xs font-mono break-all">{html.escape(after_keyword.lstrip(":").strip())}</div>'
        _append_callback_ad_row({
            "device_id": device_id,
            "device_name": get_device_name(device_id),
            "type": "Callback Levelplay",
            "event_name": display_name,
            "details": details,
            "raw_log": log_entry.strip(),
            "json_data": json_data_for_log
        })
        return

    # --- 0b. Process Android LevelPlay impression data mapper callbacks ---
    if LEVELPLAY_IMPRESSION_DATA_MAPPER_KEYWORD in log_entry:
        after_keyword = log_entry.split(LEVELPLAY_IMPRESSION_DATA_MAPPER_KEYWORD, 1)[1].strip()
        json_str = extract_json_object_from_text(after_keyword)
        details_target = None
        json_data_for_log = "{}"
        details = "LevelPlay impression data"
        if json_str:
            try:
                data = _parse_callback_json_payload(json_str) or {}
                details_target = data.get("LevelPlayImpressionData", data)
                if not isinstance(details_target, (dict, list)):
                    details_target = data
                details = format_json_html(details_target)
                json_data_for_log = json.dumps(details_target, ensure_ascii=False)
            except Exception:
                details = f'<div class="text-xs font-mono break-all text-red-600">JSON Parse Error</div><div class="text-xs font-mono break-all">{html.escape(json_str)}</div>'
        elif after_keyword:
            details = f'<div class="text-xs font-mono break-all">{html.escape(after_keyword.lstrip(":").strip())}</div>'

        display_name = _levelplay_impression_data_event_name(details_target or {})
        _append_callback_ad_row({
            "device_id": device_id,
            "device_name": get_device_name(device_id),
            "type": "Callback Levelplay",
            "event_name": display_name,
            "details": details,
            "raw_log": log_entry.strip(),
            "json_data": json_data_for_log,
        })
        return

    # --- 0c. Process AppLovin MAX callbacks ---
    max_match = MAX_CALLBACK_PATTERN.search(log_entry)
    if max_match:
        _record_named_provider_callback(
            log_entry, device_id, max_match.group(2), "Callback Max",
            _normalize_ad_format_label(max_match.group(1)),
        )
        return

    # --- 0e. Process Gadsme / Adverty callbacks (split lines joined) ---
    _flush_stale_inplayads_log(device_id)
    for keyword, callback_type, default_name in (
        (GADSME_SERVICE_KEYWORD, "Callback Gadsme", "Gadsme"),
        (ADVERTY5_KEYWORD, "Callback Adverty5", "Adverty"),
    ):
        if keyword in log_entry:
            _process_inplayads_callback_line(log_entry, device_id, keyword, callback_type, default_name)
            return

    # --- 1. HANDLING BUFFERED IMPRESSION DATA (Split Logs) ---
    # Check if we are currently buffering for this device
    with lock:
        current_buffer = incomplete_impression_logs.get(device_id, "")

    current_split_key = ""
    if "_OnLevelPlayImpressionDataReadyEvent" in current_buffer:
        current_split_key = "_OnLevelPlayImpressionDataReadyEvent"
    elif "_OnImpressionDataReadyEvent" in current_buffer:
        current_split_key = "_OnImpressionDataReadyEvent"

    split_impression_key = ""
    if "_OnLevelPlayImpressionDataReadyEvent" in log_entry:
        split_impression_key = "_OnLevelPlayImpressionDataReadyEvent"
    elif "_OnImpressionDataReadyEvent" in log_entry:
        split_impression_key = "_OnImpressionDataReadyEvent"

    is_split_impression_start = bool(split_impression_key)

    # If we are buffering, OR if this is a new split impression event
    if current_buffer or is_split_impression_start:
        with lock:
            # Re-read buffer inside lock to be safe (though simple logic here is fine)
            current_buffer = incomplete_impression_logs.get(device_id, "")
            current_split_key = ""
            if "_OnLevelPlayImpressionDataReadyEvent" in current_buffer:
                current_split_key = "_OnLevelPlayImpressionDataReadyEvent"
            elif "_OnImpressionDataReadyEvent" in current_buffer:
                current_split_key = "_OnImpressionDataReadyEvent"
            
            # Case A: Start of new log
            if current_buffer and current_split_key and split_impression_key == current_split_key:
                # Continuation line may repeat the same callback prefix; append instead of
                # resetting the buffer so two split lines become one merged record.
                current_buffer += "\n" + log_entry
            elif is_split_impression_start:
                # Reset buffer with current line
                current_buffer = log_entry
                current_split_key = split_impression_key
            elif current_split_key and current_split_key in log_entry:
                # Case B: Continuation line
                current_buffer += "\n" + log_entry # Add newline to separate lines if needed, or just string concat
            else:
                # Buffer existed but this line is not the matching continuation.
                # Keep the old buffer for its own pair and let this line continue
                # through the normal parsing path below.
                incomplete_impression_logs[device_id] = current_buffer
                current_buffer = ""

            parse_buffer = current_buffer
            if current_split_key:
                callback_marker = f"LevelPlayAdService->{current_split_key}:"
                buffer_parts = []
                for buffer_line in current_buffer.splitlines():
                    cleaned_line = buffer_line.strip()
                    if callback_marker in cleaned_line:
                        cleaned_line = cleaned_line.split(callback_marker, 1)[1].strip()
                    buffer_parts.append(cleaned_line)
                parse_buffer = ''.join(buffer_parts)

            if not parse_buffer:
                pass
            else:
                # Try to find JSON
            # 1. Find first '{'
                start_idx = parse_buffer.find('{')
            
            # If no '{' yet, just keep buffering (unless it's been too long?)
            if parse_buffer and start_idx != -1:
                # 2. Count braces to find end
                open_braces = 0
                end_idx = -1
                for i in range(start_idx, len(parse_buffer)):
                    if parse_buffer[i] == '{': open_braces += 1
                    elif parse_buffer[i] == '}': open_braces -= 1
                    
                    if open_braces == 0:
                        end_idx = i
                        break
                
                if end_idx != -1:
                    # Found complete JSON
                    json_str = parse_buffer[start_idx : end_idx+1]
                    details = ""
                    json_data_for_log = "{}"
                    display_name = "_OnLevelPlayImpressionDataReadyEvent"
                    
                    try:
                        data = _parse_callback_json_payload(json_str)
                        if data is None:
                            data = json.loads(json_str)
                        if 'impressionData' in data:
                            details_target = data['impressionData']
                        else:
                            details_target = data
                        display_name = _levelplay_impression_event_name(details_target)
                        details = format_json_html(details_target)
                        json_data_for_log = json.dumps(details_target, ensure_ascii=False)
                    except:
                        details = f'<div class="text-xs font-mono break-all text-red-600">JSON Parse Error</div><div class="text-xs font-mono break-all">{json_str}</div>'
                        json_data_for_log = "{}"

                    # Clear buffer
                    incomplete_impression_logs[device_id] = ""
                    
                    # Emit
                    _append_callback_ad_row({
                        "device_id": device_id,
                        "device_name": get_device_name(device_id),
                        "type": "Callback Levelplay",
                        "event_name": display_name,
                        "details": details,
                        "raw_log": current_buffer.strip(),
                        "json_data": json_data_for_log
                    })
                    return # Done processing this line/buffer
                else:
                     # JSON start found but not ended -> Update buffer and wait for next line
                     incomplete_impression_logs[device_id] = current_buffer
                     return # Consumed line
            elif current_buffer:
                # No JSON start found yet (e.g. log line is "_OnImpressionDataReadyEvent:" and JSON is on next line)
                incomplete_impression_logs[device_id] = current_buffer
                return # Consumed line

    # --- 2. Process "ad_" events ---
    if event_name and event_name.startswith("ad_"):
        try:
            details = format_json_html(actual_params) if actual_params else "No params"
            _append_callback_ad_row({
                "device_id": device_id,
                "device_name": get_device_name(device_id),
                "type": "Ad Event",
                "event_name": event_name,
                "details": details,
                "raw_log": log_entry.strip(),
                "json_data": json_string,
            })
        except: pass
    
    # --- 3. Process Other Callbacks ---
    callback_match = CALLBACK_LOG_PATTERN.search(log_entry)
    if callback_match:
        found_key = callback_match.group(1)
        # Skip if it is impression data (handled above)
        if "_OnImpressionDataReadyEvent" in found_key or "_OnLevelPlayImpressionDataReadyEvent" in found_key: return

        details = "N/A"
        display_name = CALLBACK_DISPLAY_NAMES.get(found_key, found_key)
        json_data_for_log = "{}"
        
        if found_key == "Receive Ironsource Impression Data LevelPlayImpressionData":
             try:
                 payload = log_entry.split(found_key, 1)[1].strip()
                 parsed_data = parse_levelplay_impression_text(payload)
                 if parsed_data:
                     display_name = _levelplay_impression_event_name(parsed_data)
                     details = format_json_html(parsed_data)
                     json_data_for_log = json.dumps(parsed_data, ensure_ascii=False)
                 else:
                     details = f'<div class="text-xs font-mono break-all">{html.escape(payload)}</div>' if payload else "Ironsource Impression Data"
             except:
                 details = "Ironsource Impression Data"
        elif "Listener" in found_key:
             # Try parsing adInfo if present
             try:
                 if 'adInfo:' in log_entry:
                     # Simple parsing for adInfo string
                     parts = log_entry.split('adInfo:')[1].strip().split(',')
                     ad_info = {}
                     for part in parts:
                         if ':' in part:
                             k, v = part.split(':', 1)
                             ad_info[k.strip()] = v.strip()
                     details = format_json_html(ad_info)
                     json_data_for_log = json.dumps(ad_info)
                 else:
                     details = "Listener Fired (No adInfo)"
             except:
                 details = "Listener Fired"

        _append_callback_ad_row({
            "device_id": device_id,
            "device_name": get_device_name(device_id),
            "type": "Callback Levelplay",
            "event_name": display_name,
            "details": details,
            "raw_log": log_entry.strip(),
            "json_data": json_data_for_log,
        })

def process_event_validator_log(event_name, actual_params, json_string, log_entry, device_id):
    global validator_seq
    if is_paused or not validator_active: 
        return
    source = "firebase"
    try:
        payload = json.loads(json_string)
        source = payload.get("source", "firebase")
    except:
        pass
    with lock:
        required_all = []
        required_all.extend(default_params)
        required_all.extend(required_params)
        specific = event_specific_params.get(event_name, [])
        required_all.extend(specific)

        required_set = set(required_all)
        actual_set = set(actual_params.keys())
        missing = sorted(required_set - actual_set)
        strange = sorted(actual_set - required_set) if required_set else []
        status = "PASSED" if not missing and not strange else "FAILED"
        
        # New Formatting Logic: Highlight missing -> Show full JSON
        details_html = ""
        if not specific and event_specific_params:
            closest = None
            best_dist = 3
            for known in event_specific_params.keys():
                d = _levenshtein_distance_limit(event_name, known, limit=2)
                if d < best_dist:
                    best_dist = d
                    closest = known
                    if best_dist == 1:
                        break
            if closest and best_dist <= 2:
                details_html += f'<div class="text-orange-600 font-bold mb-2">Possible typo: "{event_name}" ~ "{closest}"</div>'
        if missing:
            details_html += format_param_issue_html("Missing", missing, "text-red-600")
        if strange:
            details_html += format_param_issue_html("Strange", strange, "text-orange-600")
        
        details_html += format_json_html(actual_params)
        
        repeat = _accept_exact_record("validator", device_id, log_entry, event_name, source)
        if not repeat:
            return
        validator_seq += 1
        row = {"device_id": device_id, "event_name": event_name, "device_name": get_device_name(device_id), "status": status, "details": details_html, "raw_log": log_entry.strip(), "json_data": json_string, "source": source, "seq": validator_seq}
        if repeat > 1:
            row["repeat"] = repeat
        validator_results.append(row)
        # The UI receives only this new row (coalesced by live_table_emitter)
        # instead of the whole table on every event.
        validator_pending.append(row)

def _build_specific_result(item):
    """Validation row for one cached event, or None when the name filter skips it.

    This is the exact per-row logic the table always used; a full rebuild and
    a single new event now share it, so both produce identical rows.
    """
    try:
        data = json.loads(item['json_data'])
        evt = data.get('eventName')
        params = data.get('e', {})

        source = data.get('source', 'firebase')

        # Name Filter
        if specific_event_name_filters and not any(evt.startswith(f) for f in specific_event_name_filters):
            return None

        # Param Validation (Default Params + Default Events)
        status = "INFO"
        details = ""

        required_all = []
        required_all.extend(default_params)
        # If user input params, combine with defaults
        if specific_event_params_filters:
            required_all.extend(specific_event_params_filters)
        # Add event-specific params if event is in default event list
        if evt in event_specific_params:
            required_all.extend(event_specific_params.get(evt, []))

        if required_all:
            required_set = set(required_all)
            actual_set = set(params.keys())
            missing = sorted(required_set - actual_set)
            strange = sorted(actual_set - required_set)
            status = "PASSED" if not missing and not strange else "FAILED"

            if missing:
                details += format_param_issue_html("Missing", missing, "text-red-600")

            if strange:
                details += format_param_issue_html("Strange", strange, "text-orange-600")

            # Show full JSON
            details += format_json_html(params)
        else:
            # Show all params json
            details = format_json_html(params)

        row = {"device_id": item['device_id'], "device_name": get_device_name(item['device_id']), "status": status, "event_name": evt, "details": details, "raw_log": item['log'], "json_data": item['json_data'], "source": source, "seq": item.get('seq', 0)}
        if item.get('repeat'):
            row["repeat"] = item['repeat']
        return row
    except Exception:
        return None


def _apply_specific_filter_and_emit():
    """Rebuild every row (filters or profile changed) and send the whole table."""
    global specific_event_results, specific_event_pending
    with lock:
        res = []
        for item in event_log_cache:
            row = _build_specific_result(item)
            if row is not None:
                res.append(row)
        specific_event_results = res
        # The full table already contains anything still waiting for a delta.
        specific_event_pending = []
    socketio.emit('update_specific_event_table', specific_event_results)


def _emit_specific_event_snapshot(to=None):
    """Send the current table (rows already built) to one client.

    New rows reach clients as deltas, so a page that (re)connects needs the
    rows it missed once.  Pending rows are left for the next delta; the
    client ignores any row it already holds.
    """
    with lock:
        rows = list(specific_event_results)
    if to is not None:
        socketio.emit('update_specific_event_table', rows, to=to)
    else:
        socketio.emit('update_specific_event_table', rows)


def _flush_specific_event_delta():
    """Send rows added since the last flush; `min_seq` says which old rows left the cache."""
    global specific_event_pending
    with lock:
        if not specific_event_pending:
            return 0
        rows = specific_event_pending
        specific_event_pending = []
        min_seq = event_log_cache[0].get('seq', 0) if event_log_cache else 0
    socketio.emit('specific_event_delta', {"rows": rows, "min_seq": min_seq})
    return len(rows)


def _live_table_append(name, row):
    """Append one row to a live table and queue it for the next UI delta.

    Used by Load Ads, Load Ads Ext, Callback & Ads and Price Rotation: the
    row keeps every field it had, plus a `seq` the UI uses to order rows and
    to drop rows that left the table.
    """
    global live_table_seq
    with lock:
        live_table_seq += 1
        row["seq"] = live_table_seq
        LIVE_TABLE_ROWS[name].append(row)
        LIVE_TABLE_PENDING[name].append(row)


def _flush_live_table(name):
    """Send the rows queued for one table; `min_seq` marks rows that left it."""
    with lock:
        rows = LIVE_TABLE_PENDING[name]
        if not rows:
            return 0
        LIVE_TABLE_PENDING[name] = []
        table = LIVE_TABLE_ROWS[name]
        min_seq = table[0].get("seq", 0) if table else 0
    socketio.emit(LIVE_TABLE_DELTA_EVENTS[name], {"rows": rows, "min_seq": min_seq})
    return len(rows)


def _clear_live_table_pending(*names):
    with lock:
        for name in names or LIVE_TABLE_PENDING.keys():
            LIVE_TABLE_PENDING[name] = []


def _flush_validator_delta():
    """Send Validator rows added since the last flush; `min_seq` marks rows that left the table."""
    global validator_pending
    with lock:
        if not validator_pending:
            return 0
        rows = validator_pending
        validator_pending = []
        min_seq = validator_results[0].get('seq', 0) if validator_results else 0
    socketio.emit('validator_delta', {"rows": rows, "min_seq": min_seq})
    return len(rows)


def _emit_validator_snapshot(to=None):
    """Send the current Validator table to one (re)connecting client."""
    with lock:
        rows = list(validator_results)
    if to is not None:
        socketio.emit('update_validator_table', rows, to=to)
    else:
        socketio.emit('update_validator_table', rows)


def live_table_emitter():
    """Coalesce live table rows (Specific Validator, Validator): one delta per interval."""
    while True:
        time.sleep(TABLE_DELTA_INTERVAL_SECONDS)
        flushes = [("Specific Validator", _flush_specific_event_delta), ("Validator", _flush_validator_delta),
                   ("Revenue", _flush_adrevenue_delta)]
        flushes += [(name, lambda name=name: _flush_live_table(name)) for name in LIVE_TABLE_DELTA_EVENTS]
        for name, flush in flushes:
            try:
                flush()
            except Exception as exc:
                logging.warning("%s delta failed: %s", name, exc)


def cache_specific_event_log(event_name, params, json_string, log_entry, device_id):
    global specific_event_seq, specific_event_results
    if is_paused: return
    with lock:
        repeat = _accept_exact_record("specific", device_id, log_entry, event_name)
        if not repeat:
            return
        specific_event_seq += 1
        item = {'log': log_entry, 'device_id': device_id, 'json_data': json_string, 'seq': specific_event_seq}
        if repeat > 1:
            item['repeat'] = repeat
        event_log_cache.append(item)
        # Only the new event is validated and rendered; the rest of the table
        # is unchanged, so the UI receives just this row.
        row = _build_specific_result(item)
        if row is not None:
            specific_event_results.append(row)
            specific_event_pending.append(row)
        oldest_seq = event_log_cache[0].get('seq', 0)
        if specific_event_results and specific_event_results[0].get('seq', 0) < oldest_seq:
            specific_event_results = [r for r in specific_event_results if r.get('seq', 0) >= oldest_seq]

def _record_adrevenue_log(device_id, source, event_name, parsed_data, raw_log, raw_details=None, raw_event_prefix=None, skip_validation=False):
    global adrevenue_seq, adrevenue_rendered
    payload = parsed_data if isinstance(parsed_data, dict) else {}
    item = {
        "device_id": device_id,
        "device_name": get_device_name(device_id),
        "status": "INFO",
        "event_name": event_name,
        "source": source,
        "details": format_json_html(payload) if payload else (raw_details or ""),
        "raw_details": raw_details or "",
        "raw_log": raw_log.strip(),
        "json_data": json.dumps(payload, ensure_ascii=False) if payload else "{}",
        "parsed_data": payload,
        "skip_validation": skip_validation,
    }
    if raw_event_prefix:
        item["raw_event_prefix"] = raw_event_prefix
    with lock:
        repeat = _accept_exact_record("adrevenue", device_id, raw_log, source, event_name, raw_event_prefix or "")
        if repeat:
            if repeat > 1:
                item["repeat"] = repeat
            adrevenue_seq += 1
            item["seq"] = adrevenue_seq
            adrevenue_logs.append(item)
            # Validate and render only this item; earlier rows are unchanged.
            row = _build_adrevenue_row(item)
            adrevenue_rendered.append(row)
            adrevenue_pending.append(row)
            oldest_seq = adrevenue_logs[0].get("seq", 0)
            if adrevenue_rendered and adrevenue_rendered[0].get("seq", 0) < oldest_seq:
                adrevenue_rendered = [r for r in adrevenue_rendered if r.get("seq", 0) >= oldest_seq]

def _normalize_ios_appmetrica_adrevenue(ad_revenue):
    payload = ad_revenue.get("Payload") if isinstance(ad_revenue.get("Payload"), dict) else {}
    return {
        "adRevenue": ad_revenue.get("AdRevenueValue"),
        "currency": ad_revenue.get("Currency"),
        "adType": ad_revenue.get("AdType"),
        "adNetwork": ad_revenue.get("AdNetwork"),
        "adUnitId": ad_revenue.get("AdUnitId"),
        "adUnitName": ad_revenue.get("AdUnitName"),
        "adPlacementId": ad_revenue.get("AdPlacementId"),
        "adPlacementName": ad_revenue.get("AdPlacementName"),
        "precision": ad_revenue.get("Precision"),
        "payload": payload,
    }

def _normalize_ios_appsflyer_adrevenue(data):
    revenue = data.get("adRevenueData") if isinstance(data.get("adRevenueData"), dict) else {}
    if not revenue:
        revenue = data.get("logRevenue") if isinstance(data.get("logRevenue"), dict) else {}
    additional = data.get("additionalParameters") if isinstance(data.get("additionalParameters"), dict) else {}
    if not additional:
        additional = data.get("additionalParams") if isinstance(data.get("additionalParams"), dict) else {}
    return {
        "ad_network": {
            "name": "ad_revenue",
            "monetization_network": revenue.get("monetizationNetwork"),
            "event_revenue_currency": revenue.get("currencyIso4217Code"),
            "mediation_network": revenue.get("mediationNetwork"),
            "event_revenue": revenue.get("eventRevenue"),
            "payload": additional,
        }
    }

IOS_ADREVENUE_KEYWORDS = {
    "appmetrica": (
        "AppMetricaTrackingHandler->_Handle:",
        "AppMetricaAdRevenueTrackingHandler->Handle:",
        "Appmetrica TrackAdRevenueEventForOther:",
        "AppMetrica TrackAdRevenueEventForOther:",
        "Appmetrica TrackAdRevenueEvent:",
        "AppMetrica TrackAdRevenueEvent:",
    ),
    "appsflyer": (
        "AppsFlyerTrackingHandler->Track:",
        "AppsFlyerAdRevenueTrackingHandler->Handle:",
    ),
}

def _ios_adrevenue_source_and_payload(line):
    for source, keywords in IOS_ADREVENUE_KEYWORDS.items():
        for keyword in keywords:
            if keyword in line:
                if source == "appsflyer" and keyword == "AppsFlyerTrackingHandler->Track:" and "[Tracking,AppsFlyer,Ad]" not in line:
                    return None, "", ""
                if source == "appmetrica" and keyword == "AppMetricaTrackingHandler->_Handle:" and "[Tracking,AppMetrica]" not in line:
                    return None, "", ""
                return source, keyword, line.split(keyword, 1)[1].strip()
    return None, "", ""

def _buffer_ios_adrevenue_payload(device_id, source, payload_part, raw_line):
    buffer_key = f"{device_id}:{source}"
    with lock:
        current = incomplete_ios_adrevenue_logs.get(buffer_key)
        if current:
            current["payload"] += payload_part
            current["raw_log"] += "\n" + raw_line.strip()
        else:
            current = {"payload": payload_part, "raw_log": raw_line.strip()}
        if len(current["payload"]) > 50000:
            incomplete_ios_adrevenue_logs.pop(buffer_key, None)
            return None, ""

        json_str = extract_json_object_from_text(current["payload"])
        if json_str:
            incomplete_ios_adrevenue_logs.pop(buffer_key, None)
            return json_str, current["raw_log"]

        incomplete_ios_adrevenue_logs[buffer_key] = current
    return None, ""

def _buffer_ios_load_ads_ext_payload(device_id, payload_part, raw_line):
    with lock:
        current = incomplete_ios_load_ads_ext_logs.get(device_id)
        if current:
            current["payload"] += payload_part
            current["raw_log"] += "\n" + raw_line.strip()
        else:
            current = {"payload": payload_part, "raw_log": raw_line.strip()}
        if len(current["payload"]) > 50000:
            incomplete_ios_load_ads_ext_logs.pop(device_id, None)
            return None, ""

        json_str = extract_json_object_from_text(current["payload"])
        if json_str:
            incomplete_ios_load_ads_ext_logs.pop(device_id, None)
            return json_str, current["raw_log"]

        incomplete_ios_load_ads_ext_logs[device_id] = current
    return None, ""

def _loads_adrevenue_json_payload(json_str):
    for candidate in (json_str, _decode_ios_levelplay_json_text(json_str)):
        try:
            data = json.loads(candidate) if candidate else {}
            return data if isinstance(data, dict) else {}
        except Exception:
            pass
    return {}

def _is_adjust_tag_log(line):
    text = str(line or "")
    return bool(re.search(
        r'(?:'
        r'AdjustSdk|AdjustTrackingHandler|AdjustService|'
        r'\[\s*Tracking\s*,\s*Adjust\b|'
        r'\[\s*Adjust(?:Sdk)?\s*\]|'
        r'(?:^|[\s(\[])Adjust(?:\s|:|\)|\])'
        r')',
        text,
        re.IGNORECASE,
    ))


def _buffer_adjust_adrevenue_param(device_id, param_type, payload_part, raw_line):
    buffer_key = f"{device_id}:{param_type}"
    with lock:
        current = incomplete_adjust_adrevenue_logs.get(buffer_key)
        if current:
            current["payload"] += payload_part
            current["raw_log"] += "\n" + raw_line.strip()
        else:
            current = {"payload": payload_part, "raw_log": raw_line.strip()}
        if len(current["payload"]) > 50000:
            incomplete_adjust_adrevenue_logs.pop(buffer_key, None)
            return None, ""

        json_str = extract_json_object_from_text(current["payload"])
        if json_str:
            incomplete_adjust_adrevenue_logs.pop(buffer_key, None)
            return json_str, current["raw_log"]

        incomplete_adjust_adrevenue_logs[buffer_key] = current
    return None, ""


def _resume_adjust_adrevenue_param_if_needed(device_id, line):
    with lock:
        pending_keys = [key for key in incomplete_adjust_adrevenue_logs if key.startswith(f"{device_id}:")]
    for key in pending_keys:
        param_type = key.split(":", 1)[1]
        json_str, raw_log = _buffer_adjust_adrevenue_param(device_id, param_type, line.strip(), line)
        if json_str:
            return param_type, json_str, raw_log
    return None, "", ""


def process_adrevenue_log(line, device_id):
    handled = False

    if "AdRevenue Received:" in line:
        match = ADREVENUE_LOG_PATTERN.search(line)
        if match:
            content = match.group(1)
            ad_data = {}
            try:
                payload_obj = {}
                payload_match = re.search(r'payload=(\{.*?\})(?:,|$)', content)

                clean_content = content
                if payload_match:
                    payload_str = payload_match.group(1)
                    try:
                        payload_obj = json.loads(payload_str)
                    except:
                        payload_obj = {}
                    clean_content = content.replace(f'payload={payload_str}', '')

                parts = [p.strip() for p in clean_content.split(',') if p.strip()]
                for part in parts:
                    if '=' in part:
                        k, v = part.split('=', 1)
                        ad_data[k.strip()] = v.strip()

                if payload_obj:
                    ad_data['payload'] = payload_obj
            except:
                ad_data = {}

            with lock:
                _record_adrevenue_log(device_id, "appmetrica", "AdRevenue - Appmetrica", ad_data, line, content)
            handled = True

    if (not handled) and "AppsFlyer" in line and "ADREVENUE-" in line and "preparing data:" in line:
        match = APPSFLYER_ADREVENUE_PATTERN.search(line)
        if match:
            event_prefix = match.group(1).upper()
            json_str = match.group(2)
            appsflyer_data = {}
            try:
                appsflyer_data = json.loads(json_str)
            except:
                appsflyer_data = {}
            with lock:
                _record_adrevenue_log(device_id, "appsflyer", "AdRevenue - Appsflyer", appsflyer_data, line, json_str, event_prefix)
            handled = True

    purchase_match = re.search(
        r'AdjustTrackingHandler\s*->\s*_LogPurchaseVerificationResult\s*:',
        line,
        re.IGNORECASE,
    )
    if (not handled) and purchase_match:
        payload_part = line[purchase_match.end():].strip()
        json_str = extract_json_object_from_text(payload_part) or ""
        if json_str:
            verification_data = _loads_adrevenue_json_payload(json_str)
            with lock:
                _record_adrevenue_log(
                    device_id,
                    "adjust",
                    "Adjust Purchase Verification",
                    verification_data,
                    line,
                    json_str,
                    "purchase_verification",
                    skip_validation=True,
                )
            handled = True

    initialize_match = re.search(
        r'AdjustService\s*->\s*Initialize\s*:',
        line,
        re.IGNORECASE,
    )
    if (not handled) and initialize_match:
        json_str = extract_json_object_from_text(line)
        if json_str:
            adjust_config_data = _loads_adrevenue_json_payload(json_str)
            config_data = adjust_config_data.get("config") if isinstance(adjust_config_data.get("config"), dict) else adjust_config_data
            if isinstance(config_data, dict) and config_data:
                with lock:
                    _record_adrevenue_log(
                        device_id,
                        "adjust",
                        "Adjust Config",
                        config_data,
                        line,
                        json_str,
                        "config",
                        skip_validation=True,
                    )
                handled = True

    adjust_track_match = re.search(
        r'AdjustTrackingHandler\s*->\s*Track\s*:',
        line,
        re.IGNORECASE,
    )
    if (
        (not handled)
        and re.search(r'\[\s*Tracking\s*,\s*Adjust\s*,\s*Iap\s*\]', line, re.IGNORECASE)
        and adjust_track_match
    ):
        payload_part = line[adjust_track_match.end():].strip()
        json_str = extract_json_object_from_text(payload_part) or ""
        if json_str:
            iap_data = _loads_adrevenue_json_payload(json_str)
            event_name = "Adjust Subscription" if isinstance(iap_data.get("subscription"), dict) else "Adjust IAP"
            with lock:
                _record_adrevenue_log(device_id, "adjust", event_name, iap_data, line, json_str, "iap", skip_validation=True)
            handled = True

    # Some Android/iOS integrations emit AdjustTrackingHandler->Track without
    # the older [Tracking,Adjust,Iap] prefix.  Keep those records visible too;
    # do not require a particular app/process name or platform.
    if (not handled) and adjust_track_match:
        payload_part = line[adjust_track_match.end():].strip()
        json_str = extract_json_object_from_text(payload_part) or ""
        if json_str:
            adjust_data = _loads_adrevenue_json_payload(json_str)
            event_name = "Adjust Subscription" if isinstance(adjust_data.get("subscription"), dict) else "AdRevenue - Adjust Track"
            with lock:
                _record_adrevenue_log(
                    device_id,
                    "adjust",
                    event_name,
                    adjust_data,
                    line,
                    json_str,
                    "track",
                    skip_validation=True,
                )
            handled = True

    ios_source, ios_keyword, ios_payload_part = (None, "", "")
    if (not handled) and active_platform == "ios":
        ios_source, ios_keyword, ios_payload_part = _ios_adrevenue_source_and_payload(line)
    if (not handled) and active_platform == "ios" and ios_source:
        try:
            json_str, raw_log = _buffer_ios_adrevenue_payload(device_id, ios_source, ios_payload_part, line)
            if not json_str:
                return True
            data = _loads_adrevenue_json_payload(json_str)
            if ios_source == "appmetrica":
                ad_revenue = data.get("adRevenue") if isinstance(data.get("adRevenue"), dict) else {}
                if ad_revenue:
                    normalized = _normalize_ios_appmetrica_adrevenue(ad_revenue)
                elif isinstance(data, dict) and any(key in data for key in ("AdRevenueValue", "Currency", "AdNetwork", "Payload")):
                    normalized = _normalize_ios_appmetrica_adrevenue(data)
                else:
                    normalized = data
                event_name = "AdRevenue - Appmetrica"
            else:
                normalized = _normalize_ios_appsflyer_adrevenue(data) if data else {}
                event_name = "AdRevenue - Appsflyer"
            with lock:
                _record_adrevenue_log(device_id, ios_source, event_name, normalized, raw_log or line, json_str)
            handled = True
        except:
            pass

    if (not handled) and _is_adjust_tag_log(line):
        param_type, json_str, raw_log = _resume_adjust_adrevenue_param_if_needed(device_id, line)
        if json_str:
            adjust_data = _loads_adrevenue_json_payload(json_str)
            with lock:
                _record_adrevenue_log(device_id, "adjust", f"AdRevenue - Adjust {param_type}", adjust_data, raw_log or line, json_str, param_type)
            handled = True

    if (not handled) and _is_adjust_tag_log(line):
        lvl_match = re.search(r'\blvl_(signature|signed_data)\b\s+(.+)$', line)
        if lvl_match:
            field_name = f"lvl_{lvl_match.group(1)}"
            field_value = lvl_match.group(2).strip()
            lvl_data = {field_name: field_value}
            with lock:
                _record_adrevenue_log(
                    device_id,
                    "adjust",
                    "Adjust LVL",
                    lvl_data,
                    line,
                    json.dumps(lvl_data, ensure_ascii=False),
                    field_name,
                    skip_validation=True,
                )
            handled = True

    if (not handled) and _is_adjust_tag_log(line) and re.search(r'\b(callback_params|partner_params)\b', line, re.IGNORECASE):
        match = re.search(r'\b(callback_params|partner_params)\b', line, re.IGNORECASE)
        if match:
            param_type = match.group(1).lower()
            tail = line[match.end():]
            json_str, raw_log = _buffer_adjust_adrevenue_param(device_id, param_type, tail, line)
            if not json_str:
                return True
            adjust_data = _loads_adrevenue_json_payload(json_str)
            with lock:
                _record_adrevenue_log(device_id, "adjust", f"AdRevenue - Adjust {param_type}", adjust_data, raw_log or line, json_str, param_type)
            handled = True

    if (not handled) and _is_adjust_tag_log(line) and re.search(r'\bsource\b', line, re.IGNORECASE):
        match = re.search(r'(?:(?:\bsource\s+)|(?:"source"\s*:\s*"))(ironsource[A-Za-z0-9_.-]*)', line, re.IGNORECASE)
        if match:
            source_data = {"source": match.group(1)}
            with lock:
                _record_adrevenue_log(device_id, "adjust", "Adjust adrevenue", source_data, line, json.dumps(source_data, ensure_ascii=False), "source", skip_validation=True)
            handled = True

    if (not handled) and _is_adjust_tag_log(line) and ("Response:" in line or "Response string:" in line):
        match = re.search(r'Response(?:\s+string)?\s*:\s*(\{.*\})', line, re.IGNORECASE)
        if match:
            json_str = match.group(1).strip()
            response_data = _loads_adrevenue_json_payload(json_str)
            message = str(response_data.get("message", "")).lower()
            is_adjust_revenue_response = (
                bool(response_data.get("timestamp")) and (
                    (message.startswith("revenue tracked")) or
                    (message == "ad revenue tracked")
                )
            )
            if is_adjust_revenue_response:
                with lock:
                    event_name = "Adjust IAP" if message.startswith("revenue tracked") else "Adjust adrevenue"
                    _record_adrevenue_log(device_id, "adjust", event_name, response_data, line, json_str, "response", skip_validation=True)
                handled = True

    # New rows were queued by _record_adrevenue_log and leave as a delta.
    return handled

def _build_adrevenue_row(item):
    """Validated Revenue row for one recorded item (the table's exact per-row logic)."""
    parsed_data = item.get("parsed_data") or {}
    source = (item.get("source") or "appmetrica").lower()

    if source == "appsflyer":
        ad_network = parsed_data.get("ad_network") if isinstance(parsed_data.get("ad_network"), dict) else {}
        root_data = ad_network if ad_network else parsed_data
        payload_data = root_data.get("payload") if isinstance(root_data.get("payload"), dict) else {}
        custom_params = payload_data.get("custom_parameters") if isinstance(payload_data.get("custom_parameters"), dict) else {}
        validate_maps = [root_data, payload_data, custom_params]
        details_target = root_data if root_data else parsed_data
    else:
        payload_data = parsed_data.get("payload") if isinstance(parsed_data.get("payload"), dict) else {}
        validate_maps = [parsed_data, payload_data]
        details_target = parsed_data if parsed_data else item.get("raw_details", "")

    if item.get("skip_validation"):
        if item.get("event_name") == "Adjust Config":
            sending_background = parsed_data.get("IsSendingInBackgroundEnabled")
            cost_data_attr = parsed_data.get("IsCostDataInAttributionEnabled")
            ad_services = parsed_data.get("IsAdServicesEnabled")
            idfa_reading = parsed_data.get("IsIdfaReadingEnabled")
            is_adjust_config_ok = (
                sending_background is True and
                cost_data_attr is True and
                ad_services is True and
                idfa_reading is True
            )
            return ({
                **item,
                "status": "PASSED" if is_adjust_config_ok else "FAILED",
                "details": format_adjust_config_html(details_target) if isinstance(details_target, dict) else (details_target or item.get("details", "")),
            })
        return ({
            **item,
            "status": "INFO",
            "details": format_json_html(details_target) if isinstance(details_target, dict) else (details_target or item.get("details", "")),
        })

    required_all = list(adrevenue_default_params)
    normalized_source = _normalize_adrevenue_sheet_key(source)
    for alias in (
        normalized_source,
        _normalize_adrevenue_sheet_key(item.get("event_name", "")),
        "all",
    ):
        required_all.extend(adrevenue_source_params.get(alias, []))
    seen_required = []
    seen_set = set()
    for param in required_all:
        if param not in seen_set:
            seen_set.add(param)
            seen_required.append(param)

    missing = []
    skipped_ios = []
    for param in seen_required:
        if any(isinstance(m, dict) and param in m for m in validate_maps):
            continue
        if active_platform == "ios" and (
            (source == "appsflyer" and param == "custom_parameters") or
            (source == "appmetrica" and param == "autoCollected")
        ):
            skipped_ios.append(param)
            continue
        missing.append(param)

    actual_keys = set()
    for candidate in validate_maps:
        if isinstance(candidate, dict):
            actual_keys.update(candidate.keys())
    strange = sorted(actual_keys - set(seen_required)) if seen_required else []

    status = "INFO"
    if seen_required:
        status = "PASSED" if not missing else "FAILED"

    summary_parts = []
    if seen_required:
        if missing:
            summary_parts.append(format_param_issue_html("Missing", missing, "text-red-600", chunk_size=1))
        else:
            summary_parts.append("<div class='mb-2 text-xs font-medium text-green-600'>All required params found</div>")
        if skipped_ios:
            summary_parts.append(format_param_issue_html("Skip in iOS", skipped_ios, "text-slate-500", chunk_size=1))
        if strange:
            summary_parts.append(format_param_issue_html("Strange", strange, "text-orange-600", chunk_size=1))

    details_html = ''.join(summary_parts) + format_json_html(details_target)
    return ({
        **item,
        "status": status,
        "details": details_html,
    })


def _apply_adrevenue_filter_and_emit():
    """Rebuild every Revenue row (params or profile changed) and send the whole table."""
    global adrevenue_rendered, adrevenue_pending
    with lock:
        adrevenue_rendered = [_build_adrevenue_row(item) for item in adrevenue_logs]
        rendered = list(adrevenue_rendered)
        # The full table already contains anything still waiting for a delta.
        adrevenue_pending = []
    socketio.emit('update_adrevenue_table', rendered)


def _flush_adrevenue_delta():
    """Send Revenue rows added since the last flush; `min_seq` marks rows that left the table."""
    global adrevenue_pending
    with lock:
        if not adrevenue_pending:
            return 0
        rows = adrevenue_pending
        adrevenue_pending = []
        min_seq = adrevenue_logs[0].get("seq", 0) if adrevenue_logs else 0
    socketio.emit('adrevenue_delta', {"rows": rows, "min_seq": min_seq})
    return len(rows)


def _emit_live_table_snapshots(to):
    """Full tables for one (re)connecting client; new rows then arrive as deltas."""
    with lock:
        payloads = [
            ('update_load_ads', list(load_ads_events)),
            ('update_load_ads_ext', list(load_ads_ext_events)),
            ('update_callback_ad_table', list(callback_ad_logs)),
            ('update_price_rotation_table', list(price_rotation_logs)),
            ('update_adrevenue_table', list(adrevenue_rendered)),
        ]
    for event, rows in payloads:
        socketio.emit(event, rows, to=to)


def _sdk_result_group_sort_key(rows):
    statuses = {row.get("status") for row in rows if row.get("status")}
    if "FAILED" in statuses:
        return 0
    if "PASSED" in statuses:
        return 1
    if "FOUND" in statuses:
        return 2
    return 3


def _emit_sdk_check_results():
    res = []
    with lock:
        if active_platform == "ios" and not connected_devices_info:
            res.append({"status": "HEADER", "display_text": "--- iOS ---", "device_name": "iOS", "device_id": "ios"})
            res.append({"status": "WAITING", "display_text": "Waiting for iOS device...", "device_id": "ios"})

        def append_sdk_network_rows(device_id, network_key, block):
            rows = []
            if _normalize_sdk_network_name(block.get("display_name")) == "googleplayservices":
                return rows
            expected_key = block.get("expected_key") or _match_sdk_expected_key(block.get("display_name"))
            expected = sdk_check_expected_map.get(expected_key, {})
            rows.append({"status": "LABEL", "display_text": block.get("display_name", network_key), "device_id": device_id})

            actual_sdk = block.get("sdk_version", "")
            expected_sdk = expected.get("sdk", "")
            actual_adapter = block.get("adapter_version", "")
            if not actual_adapter and block.get("adapter_missing"):
                actual_adapter = "MISSING"
            expected_adapter = expected.get("adapter", "")

            if expected.get("source") == "cloudx":
                cloudx_status = _sdk_result_status(actual_adapter, expected_adapter)
                cloudx_actual_display = actual_adapter
                if cloudx_actual_display and cloudx_actual_display.upper() not in {"NOT FOUND", "MISSING"}:
                    cloudx_actual_display = _extract_sdk_comparable_version(cloudx_actual_display, expected_adapter)
                rows.append({
                    "status": cloudx_status,
                    "display_text": f"Adapter Version  Actual: {cloudx_actual_display or 'NOT FOUND'}  Expected: {expected_adapter or '—'}",
                    "device_id": device_id
                })
                expected_native = expected.get("sdk", "")
                if expected.get("source") == "cloudx" and expected_native:
                    actual_native = block.get("native_version", "")
                    native_status = _sdk_result_status(actual_native, expected_native)
                    native_actual_display = actual_native
                    if native_actual_display and native_actual_display.upper() not in {"NOT FOUND", "MISSING"}:
                        native_actual_display = _extract_sdk_comparable_version(native_actual_display, expected_native)
                    rows.append({
                        "status": native_status,
                        "display_text": f"Native Version  Actual: {native_actual_display or 'NOT FOUND'}  Expected: {expected_native}",
                        "device_id": device_id
                    })
                return rows

            if bool(expected_sdk) ^ bool(expected_adapter):
                if expected_sdk:
                    actual_single = actual_sdk
                    expected_single = expected_sdk
                else:
                    actual_single = actual_adapter
                    expected_single = expected_adapter
                single_status = _sdk_result_status(actual_single, expected_single)
                actual_single_display = actual_single
                if actual_single_display and actual_single_display.upper() not in {"NOT FOUND", "MISSING"}:
                    actual_single_display = _extract_sdk_comparable_version(actual_single_display, expected_single)
                rows.append({
                    "status": single_status,
                    "display_text": f"Version  Actual: {actual_single_display or 'NOT FOUND'}  Expected: {expected_single}",
                    "device_id": device_id
                })
            else:
                sdk_status = _sdk_result_status(actual_sdk, expected_sdk)
                actual_sdk_display = actual_sdk
                if actual_sdk_display and actual_sdk_display.upper() not in {"NOT FOUND", "MISSING"}:
                    actual_sdk_display = _extract_sdk_comparable_version(actual_sdk_display, expected_sdk)
                rows.append({
                    "status": sdk_status,
                    "display_text": f"SDK  Actual: {actual_sdk_display or 'NOT FOUND'}  Expected: {expected_sdk}",
                    "device_id": device_id
                })

                adapter_status = _sdk_result_status(actual_adapter, expected_adapter)
                actual_adapter_display = actual_adapter
                if actual_adapter_display and actual_adapter_display.upper() not in {"NOT FOUND", "MISSING"}:
                    actual_adapter_display = _extract_sdk_comparable_version(actual_adapter_display, expected_adapter)
                rows.append({
                    "status": adapter_status,
                    "display_text": f"Adapter  Actual: {actual_adapter_display or 'NOT FOUND'}  Expected: {expected_adapter}",
                    "device_id": device_id
                })
            return rows

        for dev in connected_devices_info:
            res.append({"status": "HEADER", "display_text": f"--- {dev['name']} ---", "device_name": dev['name'], "device_id": dev['id']})
            device_state = sdk_check_runtime_state.get(dev['id'], {})
            if not device_state and not sdk_check_expected_order:
                wait_text = "Waiting for iOS SDK logs..." if active_platform == "ios" else "Waiting for IntegrationHelper logs..."
                res.append({"status": "WAITING", "display_text": wait_text, "device_id": dev['id']})
                continue

            _ensure_sdk_expected_blocks_for_device(dev['id'])
            device_state = sdk_check_runtime_state.get(dev['id'], {})
            in_list_keys = [key for key in _sdk_state_network_keys(dev['id']) if key in sdk_check_expected_map]
            not_in_list_keys = [key for key in _sdk_state_network_keys(dev['id']) if key not in sdk_check_expected_map]

            in_list_groups = []
            for network_key in in_list_keys:
                rows = append_sdk_network_rows(dev['id'], network_key, device_state.get(network_key, {}))
                if rows:
                    in_list_groups.append(rows)
            for rows in sorted(in_list_groups, key=_sdk_result_group_sort_key):
                res.extend(rows)

            if not_in_list_keys:
                res.append({"status": "SECTION", "display_text": "----------- Not in List -------", "device_id": dev['id']})
                not_in_list_groups = []
                for network_key in not_in_list_keys:
                    rows = append_sdk_network_rows(dev['id'], network_key, device_state.get(network_key, {}))
                    if rows:
                        not_in_list_groups.append(rows)
                for rows in sorted(not_in_list_groups, key=_sdk_result_group_sort_key):
                    res.extend(rows)
    socketio.emit('update_sdk_check_table', res)


def _sdk_check_block_for_device(device_id, network_name):
    device_state = sdk_check_runtime_state.setdefault(device_id, {})
    raw_network_key = _normalize_sdk_network_name(network_name)
    expected_key = _match_sdk_expected_key(network_name) or raw_network_key
    storage_key = expected_key or raw_network_key
    block = device_state.get(storage_key)
    if not block:
        expected = sdk_check_expected_map.get(expected_key, {})
        block = {
            "display_name": network_name.strip() or expected.get("display_name", network_name.strip()),
            "sdk_version": "",
            "adapter_version": "",
            "native_version": "",
            "observed_network_name": "",
            "adapter_missing": False,
            "verification": "",
            "expected_key": expected_key,
            "updated_at": time.time(),
        }
        if expected.get("display_name"):
            block["display_name"] = expected.get("display_name")
        device_state[storage_key] = block
    else:
        expected_key = block.get("expected_key") or _match_sdk_expected_key(network_name) or raw_network_key
        expected = sdk_check_expected_map.get(expected_key, {})
        block["display_name"] = expected.get("display_name") or network_name.strip() or block["display_name"] or expected.get("display_name", network_name.strip())
        block["expected_key"] = expected_key
        block["updated_at"] = time.time()
    return block


def _process_sdk_cloudx_adapter_metadata_line(line, device_id):
    """Read Cloudx adapter metadata without using the IntegrationHelper state machine."""
    if active_platform != "android":
        return False

    match = SDK_CLOUDX_ADAPTER_METADATA_PATTERN.search(str(line or ""))
    if not match:
        return False

    actual_network = match.group(1).strip()
    adapter_version = match.group(2).strip()
    native_match = SDK_CLOUDX_NATIVE_METADATA_PATTERN.search(str(line or ""))
    expected_key = _match_cloudx_sdk_expected_key(actual_network)
    if not expected_key:
        return False

    expected = sdk_check_expected_map.get(expected_key, {})
    display_name = expected.get("display_name") or actual_network
    block = _sdk_check_block_for_device(device_id, display_name)
    changed = (
        block.get("adapter_version") != adapter_version
        or block.get("adapter_missing")
        or block.get("expected_key") != expected_key
    )
    block["adapter_version"] = adapter_version
    block["adapter_missing"] = False
    if expected.get("source") == "cloudx" and native_match:
        native_version = native_match.group(1).strip()
        if block.get("native_version") != native_version:
            changed = True
        block["native_version"] = native_version
    block["expected_key"] = expected_key
    block["display_name"] = display_name
    block["updated_at"] = time.time()
    return changed


def _process_sdk_cloudx_http_metadata_line(line, device_id):
    """Read the exact CloudX SDK telemetry entry without touching - Cloudx rows."""
    if active_platform != "android":
        return False
    raw_line = str(line or "")
    if not SDK_CLOUDX_HTTP_METADATA_PATTERN.search(raw_line):
        return False

    expected_key = _normalize_sdk_network_name("CloudX")
    expected = sdk_check_expected_map.get(expected_key, {})
    if not expected or expected.get("source") == "cloudx":
        return False

    plugin_version = _extract_json_field_version(raw_line, "pluginVersion")
    native_version = _extract_json_field_version(raw_line, "sdkVersion")
    if not plugin_version and not native_version:
        return False

    adapter_version = _extract_sdk_comparable_version(plugin_version, expected.get("adapter")) if plugin_version else ""
    sdk_version = _extract_sdk_comparable_version(native_version, expected.get("sdk")) if native_version else ""
    if not adapter_version and not sdk_version:
        return False

    display_name = expected.get("display_name") or "CloudX"
    block = _sdk_check_block_for_device(device_id, display_name)
    changed = False
    if adapter_version and (
        block.get("adapter_version") != adapter_version or block.get("adapter_missing")
    ):
        block["adapter_version"] = adapter_version
        block["adapter_missing"] = False
        changed = True
    if sdk_version and block.get("sdk_version") != sdk_version:
        block["sdk_version"] = sdk_version
        changed = True
    block["expected_key"] = expected_key
    block["display_name"] = display_name
    block["updated_at"] = time.time()
    return changed


# --- THREADS & PROCESSES ---

def _process_sdk_check_line(line, device_id):
    if is_paused or not sdk_check_active:
        return

    changed = False
    with lock:
        if _process_sdk_max_stream_line(line, device_id):
            changed = True
        if _process_sdk_cloudx_http_metadata_line(line, device_id):
            changed = True
        if _process_sdk_cloudx_adapter_metadata_line(line, device_id):
            changed = True

        if "IntegrationHelper" in line:
            current_network = sdk_check_current_network.get(device_id, "")
            header_match = SDK_HEADER_PATTERN.search(line)
            if header_match:
                current_network = header_match.group(1).strip()
                # Version lines do not name their network: they belong to the
                # header above. Each header takes one SDK and one Adapter line;
                # more than that means the next header was lost from the log,
                # and its versions must not land on this network.
                _sdk_check_block_for_device(device_id, current_network)["open_fields"] = {"sdk", "adapter"}
                sdk_check_current_network[device_id] = current_network
                changed = True
            else:
                sdk_match = SDK_VERSION_LINE_PATTERN.search(line) or IOS_SDK_VERSION_LINE_PATTERN.search(line)
                adapter_match = SDK_ADAPTER_VERSION_LINE_PATTERN.search(line) or IOS_ADAPTER_VERSION_LINE_PATTERN.search(line)
                adapter_missing_match = SDK_ADAPTER_MISSING_PATTERN.search(line) or IOS_ADAPTER_MISSING_PATTERN.search(line)
                verification_match = SDK_VERIFICATION_PATTERN.search(line) or IOS_VERIFICATION_PATTERN.search(line)

                if verification_match:
                    current_network = verification_match.group(1).strip()
                    block = _sdk_check_block_for_device(device_id, current_network)
                    status = verification_match.group(2).strip().upper()
                    if block.get("verification") != status:
                        block["verification"] = status
                        changed = True
                    sdk_check_current_network[device_id] = current_network
                    block["open_fields"] = set()  # the result line closes the block

                target_network = current_network
                if target_network:
                    block = _sdk_check_block_for_device(device_id, target_network)
                    block_expected_key = block.get("expected_key") or _match_sdk_expected_key(target_network) or _normalize_sdk_network_name(target_network)
                    if block_expected_key != "firebasecrashlytics":
                        open_fields = block.setdefault("open_fields", set())
                        if sdk_match and "sdk" not in open_fields:
                            sdk_match = None
                        if (adapter_match or adapter_missing_match) and "adapter" not in open_fields:
                            adapter_match = adapter_missing_match = None
                        if sdk_match:
                            open_fields.discard("sdk")
                        if adapter_match or adapter_missing_match:
                            open_fields.discard("adapter")
                        if sdk_match:
                            sdk_version = sdk_match.group(1).strip()
                            if block.get("sdk_version") != sdk_version:
                                block["sdk_version"] = sdk_version
                                changed = True
                        if adapter_match:
                            adapter_version = adapter_match.group(1).strip()
                            if block.get("adapter_version") != adapter_version or block.get("adapter_missing"):
                                block["adapter_version"] = adapter_version
                                block["adapter_missing"] = False
                                changed = True
                        elif adapter_missing_match:
                            if not block.get("adapter_missing") or block.get("adapter_version"):
                                block["adapter_missing"] = True
                                block["adapter_version"] = ""
                                changed = True

        # iOS: a line that filled an ad-network row comes from the game process.
        if changed and active_platform == "ios" and _sdk_ios_mark_game_process(line, device_id):
            changed = True
        if changed and active_platform == "android" and _sdk_android_mark_game_pid(line, device_id):
            changed = True
        if _process_sdk_external_line(line, device_id):
            changed = True

    if changed:
        _emit_sdk_check_results()


ANDROID_LOGCAT_LOOKBACK_SECONDS = 1.0


def _android_logcat_start_cursor():
    """Return a logcat cursor just before opening a continuous stream.

    ``adb logcat`` otherwise replays the device ring buffer every time its
    subprocess is recreated.  A one-second lookback covers the tiny startup
    race without replaying minutes of old events after a reconnect.
    """
    cursor_time = time.time() - ANDROID_LOGCAT_LOOKBACK_SECONDS
    return time.strftime("%m-%d %H:%M:%S.000", time.localtime(cursor_time))


def _android_logcat_stream_command(device_id, pid=None):
    command = [
        ADB_EXECUTABLE,
        "-s",
        device_id,
        "logcat",
        "-v",
        "threadtime",
        "-T",
        _android_logcat_start_cursor(),
    ]
    if pid:
        command.append(f"--pid={pid}")
    return command


def adb_log_reader(device_id):
    print(f"INFO: Starting log reader for {device_id}")
    proc = None
    reader_thread = threading.current_thread()
    try:
        proc = subprocess.Popen(
            _android_logcat_stream_command(device_id),
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            bufsize=1,
            text=True,
            encoding='utf-8',
            errors='ignore',
            creationflags=creation_flags,
        )
        
        for line in iter(proc.stdout.readline, ''):
            if not line: break
            if active_platform != "android":
                continue
            _process_android_runtime_line(line, device_id)

    except Exception as e:
        print(f"Error {device_id}: {e}")
    finally:
        _safe_runtime_call("Android final event buffer", _flush_android_event_log_buffer, device_id)
        if proc and proc.poll() is None:
            try:
                proc.terminate()
            except Exception:
                pass
        with lock:
            if active_log_readers.get(device_id) is reader_thread:
                active_log_readers.pop(device_id, None)

def _exited_by_itself(proc):
    """True when the process ended without being stopped by a signal (our own terminate)."""
    try:
        return proc is not None and proc.wait(timeout=5) >= 0
    except Exception:
        return False


def ios_log_reader(device_id):
    print(f"INFO: Starting iOS log reader for {device_id}")
    proc = None
    is_os_trace = is_usb_relay = False
    lines_seen = 0
    reader_thread = threading.current_thread()
    try:
        cmd = _resolve_ios_syslog_command(device_id)
        if not cmd:
            print("WARNING: No iOS syslog command found. Install idevicesyslog or tidevice.")
            return
        is_os_trace = IOS_OS_TRACE_BRIDGE_MARKER in " ".join(cmd)
        is_usb_relay = IOS_USB_RELAY_BRIDGE_MARKER in " ".join(cmd)
        print(f"INFO: iOS syslog command for {device_id}: "
              f"{'os_trace (pymobiledevice3)' if is_os_trace else 'syslog over USB (pymobiledevice3)' if is_usb_relay else ' '.join(cmd)}")
        proc = subprocess.Popen(
            cmd,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            encoding='utf-8',
            errors='ignore',
            creationflags=creation_flags,
            # tidevice is a Python program: keep its pipe output unbuffered so
            # lines arrive as they are logged instead of in bursts.
            env=dict(os.environ, PYTHONUNBUFFERED="1"),
        )
        _begin_package_log_stream(device_id)
        with lock:
            active_ios_log_processes[device_id] = proc
            active_ios_log_started_at[device_id] = time.time()
            active_ios_log_last_seen[device_id] = time.time()
            active_ios_log_commands[device_id] = "os_trace" if is_os_trace else "usb_relay" if is_usb_relay else os.path.basename(cmd[0])

        for raw_chunk in iter(proc.stdout.readline, ''):
            if not raw_chunk:
                break
            lines_seen += 1
            with lock:
                active_ios_log_last_seen[device_id] = time.time()
            if active_platform != "ios":
                continue
            # Package Log detects the actual stream framing. The executable
            # name alone cannot tell us whether the relay payload is newline
            # or NUL-delimited.
            _safe_runtime_call(
                "iOS Package Log stream",
                process_ios_package_log_stream_chunk,
                device_id,
                raw_chunk,
            )
            logical_lines = raw_chunk.replace("\x00", "\n").splitlines()

            for raw_line in logical_lines:
                if not raw_line:
                    continue
                _process_ios_runtime_line(raw_line, device_id)
    except Exception as e:
        print(f"iOS log reader error {device_id}: {e}")
    finally:
        if is_os_trace and lines_seen == 0:
            # pymobiledevice3 could not open os_trace on this phone: the next
            # reader (started by the device manager) uses tidevice instead.
            print(f"WARNING: iOS os_trace gave no logs for {device_id}; using syslog")
            ios_os_trace_failed_devices.add(device_id)
        if is_usb_relay and lines_seen == 0 and _exited_by_itself(proc) and device_id in _list_ios_device_ids():
            # Still on the cable but no logs (not when the cable was just pulled out).
            print(f"WARNING: the USB syslog bridge gave no logs for {device_id}; using tidevice")
            ios_usb_relay_failed_devices.add(device_id)
        _flush_ios_event_log_buffer(device_id)
        _safe_runtime_call("iOS Package Log NUL flush", _flush_ios_package_log_frame_buffer, device_id)
        _safe_runtime_call("iOS Package Log line flush", _flush_ios_package_log_buffer, device_id)
        with lock:
            # A stalled-reader restart must never let an old reader's finally
            # block remove the dictionaries belonging to its replacement.
            current_reader = active_ios_log_readers.get(device_id)
            current_process = active_ios_log_processes.get(device_id)
            owns_reader_state = current_reader is reader_thread
            owns_process_state = current_process is proc
            if owns_reader_state:
                active_ios_log_readers.pop(device_id, None)
                active_ios_log_started_at.pop(device_id, None)
                active_ios_log_last_seen.pop(device_id, None)
                active_ios_log_commands.pop(device_id, None)
            if owns_process_state:
                active_ios_log_processes.pop(device_id, None)
            if owns_reader_state or (current_reader is None and current_process is None):
                incomplete_ios_max_load_ads_logs.pop(device_id, None)
                incomplete_ios_event_logs.pop(device_id, None)
                active_ios_package_log_stream_modes.pop(device_id, None)
        if proc and proc.poll() is None:
            try:
                proc.terminate()
            except Exception:
                pass

def _restart_ios_log_readers():
    ios_os_trace_failed_devices.clear()
    ios_usb_relay_failed_devices.clear()
    with lock:
        device_ids = set(active_ios_log_readers) | set(active_ios_log_processes)
    for device_id in device_ids:
        _stop_ios_log_reader(device_id)


def _stop_ios_log_reader(device_id):
    with lock:
        proc = active_ios_log_processes.get(device_id)
        thread = active_ios_log_readers.get(device_id)

    if proc and proc.poll() is None:
        try:
            proc.terminate()
            proc.wait(timeout=2)
        except Exception:
            try:
                proc.kill()
            except Exception:
                pass

    if thread and thread is not threading.current_thread():
        thread.join(timeout=2)

    with lock:
        # Keep a still-running old reader registered. device_manager will see
        # it on the next pass and retry the stop instead of starting a second
        # reader for the same device.
        if thread and thread.is_alive():
            return False
        if active_ios_log_readers.get(device_id) is thread:
            active_ios_log_readers.pop(device_id, None)
            active_ios_log_started_at.pop(device_id, None)
            active_ios_log_last_seen.pop(device_id, None)
            active_ios_log_commands.pop(device_id, None)
        if active_ios_log_processes.get(device_id) is proc:
            active_ios_log_processes.pop(device_id, None)
        ios_device_missing_polls.pop(device_id, None)
        if device_id not in active_ios_log_readers and device_id not in active_ios_log_processes:
            incomplete_ios_max_load_ads_logs.pop(device_id, None)
            incomplete_ios_event_logs.pop(device_id, None)
            active_ios_package_log_stream_modes.pop(device_id, None)
    return True

def device_manager():
    global connected_devices_info
    while True:
        platform = active_platform
        generation = platform_generation
        try:
            if platform == "ios":
                observed_ids = _observe_ios_device_ids()
                readers_to_stop = []
                stale_reader_ids = set()
                with lock:
                    if generation != platform_generation or active_platform != platform:
                        continue
                    known_ids = set(active_ios_log_readers) | set(active_ios_log_processes)
                    known_ids.update(
                        device.get("id", "")
                        for device in connected_devices_info
                        if device.get("id")
                    )
                    ids = _stabilize_ios_device_ids(observed_ids, known_ids)
                    # A streaming reader survives discovery misses; a reader
                    # gone from discovery and silent is stale; an alive but
                    # silent reader of a connected phone is restarted.
                    readers_to_stop, stale_reader_ids = _ios_readers_to_stop(observed_ids, time.time())
                    ids.difference_update(stale_reader_ids)
                    ids.update(set(active_ios_log_readers) - stale_reader_ids)
                    ids.update(set(active_ios_log_processes) - stale_reader_ids)

                for did, reason in readers_to_stop:
                    print(f"WARNING: Stopping iOS log reader for {did} ({reason})")
                    _stop_ios_log_reader(did)

                with lock:
                    if generation != platform_generation or active_platform != platform:
                        continue
                    # Only start readers for a freshly observed device. A
                    # grace-kept ID must remain visible, but must not spawn a
                    # new tidevice process while discovery is temporarily
                    # empty.
                    active_ios_reader_ids = set(active_ios_log_readers) | set(active_ios_log_processes)
                    for did in observed_ids - active_ios_reader_ids:
                        t = threading.Thread(target=ios_log_reader, args=(did,), daemon=True)
                        active_ios_log_readers[did] = t
                        t.start()

                    connected_devices_info = [_make_device_info(i, 'ios') for i in ids]
                if generation != platform_generation or active_platform != platform:
                    continue
                if connected_devices_info:
                    socketio.emit('device_status', {"platform": platform, "connected_devices": connected_devices_info})
                else:
                    socketio.emit('device_status', {
                        "platform": platform,
                        "connected_devices": [],
                        "message": _ios_device_status_message()
                    })
                _emit_sdk_check_results()
            else:
                with lock:
                    if generation != platform_generation or active_platform != platform:
                        continue
                    ios_readers_to_stop = set(active_ios_log_readers) | set(active_ios_log_processes)
                for did in ios_readers_to_stop:
                    _stop_ios_log_reader(did)

                if generation != platform_generation or active_platform != platform:
                    continue
                output = subprocess.run([ADB_EXECUTABLE, 'devices'], capture_output=True, text=True, creationflags=creation_flags).stdout
                ids = {l.split('\t')[0] for l in output.strip().split('\n')[1:] if '\tdevice' in l}
                ids = {did for did in ids if not _adb_id_is_wifi(did)}
                
                with lock:
                    if generation != platform_generation or active_platform != platform:
                        continue
                    # A reader can exit while ADB still reports the device
                    # (for example after a transient logcat failure). Remove
                    # dead thread handles so the next pass starts a fresh
                    # reader instead of leaving every event tab stalled.
                    for did in list(active_log_readers.keys()):
                        reader = active_log_readers.get(did)
                        if did in ids and reader is not None and not reader.is_alive():
                            active_log_readers.pop(did, None)
                    for did in ids - set(active_log_readers.keys()):
                        t = threading.Thread(target=adb_log_reader, args=(did,), daemon=True)
                        active_log_readers[did] = t
                        t.start()
                    
                    for did in set(active_log_readers.keys()) - ids:
                        del active_log_readers[did]
                    
                    connected_devices_info = [_make_device_info(i, 'android') for i in ids]
                if generation != platform_generation or active_platform != platform:
                    continue
                if connected_devices_info:
                    socketio.emit('device_status', {"platform": platform, "connected_devices": connected_devices_info})
                else:
                    socketio.emit('device_status', {
                        "platform": platform,
                        "connected_devices": [],
                        "message": f"Waiting... (ADB: {ADB_EXECUTABLE})"
                    })
        except Exception as e:
            if generation == platform_generation and active_platform == platform:
                socketio.emit('device_status', {
                    "platform": platform,
                    "connected_devices": [],
                    "message": f"{'iOS' if platform == 'ios' else 'ADB'} error: {e}"
                })
        time.sleep(3)

def _append_package_log_row(device_id, raw_log, time_str="", time_display="", level="", tag="", message="", is_error=False,
                            pid="", tid=""):
    global package_log_seq
    device_name = ""
    raw_text = str(raw_log or "").strip()
    if len(raw_text) > MAX_PACKAGE_LOG_RECORD_CHARS:
        raw_text = raw_text[:MAX_PACKAGE_LOG_RECORD_CHARS] + "\n[Package Log record truncated]"
    message_text = str(message or "").strip()
    if len(message_text) > MAX_PACKAGE_LOG_RECORD_CHARS:
        message_text = message_text[:MAX_PACKAGE_LOG_RECORD_CHARS] + "\n[Package Log message truncated]"
    with lock:
        # A Package Log consumer can deliver one final line after Clear All
        # asks its subprocess to stop. Do not let that tail recreate rows
        # after the UI has already been cleared.
        if not target_package_name:
            return
        session_id = active_package_log_session_id
        if not _accept_exact_record("package", device_id, raw_text, session_id or "",
                                    _package_line_occurrence(device_id, raw_text)):
            return
        device_name = get_device_name(device_id)
        # Assign `seq` inside the lock that also orders the cache, so seq
        # order always equals cache order.
        package_log_seq += 1
        seq = package_log_seq
        package_log_cache.append({
            'seq': seq,
            'stream': package_log_stream_id,
            'device_id': device_id,
            'device_name': device_name,
            'log': raw_text,
            'time': time_str,
            'time_display': time_display or time_str,
            'level': level,
            'tag': tag,
            'message': message_text,
            'pid': str(pid or ""),
            'tid': str(tid or ""),
            'timestamp': time.time(),
            'is_error': is_error
        })
        if session_id:
            # Keep the cache append and its database enqueue in the same
            # critical section so Clear All cannot drain the queue and then
            # receive a late row from the old session.
            _enqueue_package_log_db_row((
                session_id,
                time.time(),
                time_display or time_str,
                device_id,
                device_name,
                level,
                tag,
                message_text,
                raw_text,
                1 if is_error else 0,
                seq,
            ))
        return True

def _ios_package_log_matches_target(raw_log, bundle_search):
    """Match iOS package logs by the record's process header, not its body."""
    lines = [line.strip() for line in str(raw_log or "").splitlines() if line.strip()]
    if not lines:
        return False
    first_line = lines[0]
    search = str(bundle_search or "").casefold()
    if IOS_LOG_RECORD_START_PATTERN.match(first_line):
        process_match = re.match(
            rf'^{IOS_LOG_TIMESTAMP_PATTERN}\s+\S+\s+'
            r'([^\s(\[]+)(?:\([^)]*\))?\[\d+\]\s+<[^>]+>:',
            first_line,
        )
        if process_match:
            return search in process_match.group(1).casefold()
        return search in first_line.casefold()
    return search in str(raw_log or "").casefold()


def process_ios_package_log_line(log_obj, feed_max=False):
    # Package Log has its own Pause/Resume control in the UI.  The global
    # validation pause must not silently stop package capture.
    if active_platform != "ios":
        return
    raw_log = log_obj.get("raw_log", "")
    # Only NUL-framed records need a second MAX-parser entry point. Normal
    # newline streams are already sent to the MAX parser line-by-line by the
    # iOS reader; feeding the completed Package Log record again can duplicate
    # or merge unrelated records.
    if feed_max and raw_log:
        process_load_ads_max_log(raw_log, log_obj.get("device_id", ""))
    with lock:
        bundle_search = target_package_name
    if not bundle_search:
        return
    if not _ios_package_log_matches_target(raw_log, bundle_search):
        return

    time_str = ""
    time_display = ""
    match = IOS_LOG_TIMESTAMP_CAPTURE_PATTERN.match(raw_log.strip())
    if match:
        time_str = match.group("timestamp")
        time_display = time_str.split()[-1]
    level = ""
    level_match = re.search(r'<(Error|Fault|Warning|Notice|Debug|Info)>', raw_log, re.IGNORECASE)
    if level_match:
        level_name = level_match.group(1).lower()
        level = {"error": "E", "fault": "F", "warning": "W", "notice": "I", "debug": "D", "info": "I"}.get(level_name, level_name[:1].upper())
    is_error = level in {"E", "F"}
    tag = log_obj.get("tag", "")
    message = log_obj.get("message", raw_log).strip()
    pid = ""
    ios_process_match = re.match(
        rf'^{IOS_LOG_TIMESTAMP_PATTERN}\s+\S+\s+'
        r'([^\s(\[]+)(?:\([^)]*\))?\[(\d+)\]\s+<[^>]+>:\s*(.*)$',
        raw_log.strip(),
        re.DOTALL,
    )
    if ios_process_match:
        tag = ios_process_match.group(1).strip()
        pid = ios_process_match.group(2)
        message = ios_process_match.group(3).strip()
    _safe_runtime_call(
        "iOS Package Log row",
        _append_package_log_row,
        log_obj.get("device_id", ""),
        raw_log,
        time_str,
        time_display,
        level,
        tag,
        message,
        is_error,
        pid,
    )


def _flush_ios_package_log_buffer(device_id):
    """Flush one buffered iOS syslog record into Package Log only."""
    with lock:
        raw_record = active_ios_package_log_buffers.pop(device_id, "")
    if not raw_record or active_platform != "ios":
        return
    process_ios_package_log_line(_normalize_ios_log_line(raw_record, device_id))


def _flush_ios_package_log_frame_buffer(device_id):
    """Flush one NUL-framed tidevice record into Package Log only."""
    with lock:
        raw_record = active_ios_package_log_frame_buffers.pop(device_id, "")
    if not raw_record or active_platform != "ios":
        return
    process_ios_package_log_line(
        _normalize_ios_log_line(raw_record.strip("\r\n"), device_id),
        feed_max=True,
    )


def process_ios_package_log_stream_chunk(device_id, raw_chunk):
    """Consume iOS syslog in either newline or NUL-delimited form.

    tidevice forwards the syslog relay payload as-is, so its stdout is not
    guaranteed to be NUL-delimited. Detect the framing from the stream instead
    of assuming it from the executable name; otherwise every newline record is
    accumulated into one giant buffer and a single matching app line can pull
    kernel/daemon records into Package Log.
    """
    if active_platform != "ios":
        return
    if not raw_chunk:
        return

    switch_to_nul = False
    with lock:
        stream_mode = active_ios_package_log_stream_modes.get(device_id)
        if stream_mode is None:
            stream_mode = "nul" if "\x00" in raw_chunk else "line"
            active_ios_package_log_stream_modes[device_id] = stream_mode
        elif stream_mode == "line" and "\x00" in raw_chunk:
            # A relay may expose the first delimiter only after readline()
            # has already returned a few newline chunks. Finish the normal
            # record before switching modes rather than mixing buffers.
            active_ios_package_log_stream_modes[device_id] = "nul"
            stream_mode = "nul"
            switch_to_nul = True

    if switch_to_nul:
        _flush_ios_package_log_buffer(device_id)

    if stream_mode == "nul":
        with lock:
            buffered = active_ios_package_log_frame_buffers.get(device_id, "")
            combined = buffered + raw_chunk
            frames = combined.split("\x00")
            remainder = frames.pop()
            # A broken relay must not let an unterminated frame grow without
            # bound. A normal MAX/syslog record is far below this limit.
            active_ios_package_log_frame_buffers[device_id] = (
                remainder if len(remainder) <= MAX_IOS_PACKAGE_LOG_BUFFER_CHARS else ""
            )

        for frame in frames:
            frame = frame.strip("\r\n")
            if frame:
                process_ios_package_log_line(
                    _normalize_ios_log_line(frame, device_id),
                    feed_max=True,
                )
        return

    for raw_line in raw_chunk.splitlines():
        if raw_line:
            process_ios_package_log_stream_line(
                device_id,
                _normalize_ios_log_line(raw_line, device_id),
            )


def process_ios_package_log_stream_line(device_id, log_obj):
    """Keep iOS multiline records intact without changing other iOS tabs."""
    if active_platform != "ios":
        return
    raw_line = (log_obj.get("raw_log", "") or "").rstrip("\r\n")
    if not raw_line:
        return

    if IOS_LOG_RECORD_START_PATTERN.match(raw_line):
        _flush_ios_package_log_buffer(device_id)
        with lock:
            active_ios_package_log_buffers[device_id] = raw_line
        return

    with lock:
        current = active_ios_package_log_buffers.get(device_id)
        if current is not None:
            combined = f"{current}\n{raw_line}"
            active_ios_package_log_buffers[device_id] = (
                combined if len(combined) <= MAX_IOS_PACKAGE_LOG_BUFFER_CHARS else ""
            )
            return

    # Preserve the old behavior for unstructured/prelude lines that arrive
    # before the first timestamped syslog record.
    process_ios_package_log_line(log_obj)

def _append_package_log_row_from_consumer(device_id, logcat_process, *row_args):
    """Append only while this consumer still owns the live Package stream."""
    with lock:
        current_process = active_logcat_processes.get(device_id)
        if not target_package_name:
            return False
        # Direct parser tests do not register a process. In production a
        # registered replacement must always invalidate the old consumer.
        if current_process is not None and current_process is not logcat_process:
            return False
        return _append_package_log_row(device_id, *row_args)


def package_log_consumer(device_id, logcat_process):
    try:
        for line in iter(logcat_process.stdout.readline, ''):
            if not line: break
            with lock:
                current_process = active_logcat_processes.get(device_id)
                if not target_package_name:
                    break
                if current_process is not None and current_process is not logcat_process:
                    break
            is_error = bool(re.search(r'^\S+\s+\S+\s+\d+\s+\d+\s+[EF]\s', line))
            time_str = ""
            time_display = ""
            level = ""
            tag = ""
            pid = ""
            tid = ""
            message = line.strip()
            # Try to parse standard logcat format: MM-DD HH:MM:SS.mmm PID TID LEVEL TAG: message
            m = re.match(r'^(\d{2}-\d{2}\s+\d{2}:\d{2}:\d{2}\.\d+)\s+(\d+)\s+(\d+)\s+([A-Z])\s+([^:]+):\s*(.*)$', line.strip())
            if m:
                time_str = m.group(1)
                pid = m.group(2)
                tid = m.group(3)
                level = m.group(4)
                tag = m.group(5).strip()
                message = m.group(6).strip()
                # Prefer shorter time display to save width: HH:MM:SS.mmm
                if ' ' in time_str:
                    time_display = time_str.split(' ', 1)[1]
            _safe_runtime_call(
                "Android Package Log row",
                _append_package_log_row_from_consumer,
                device_id,
                logcat_process,
                line,
                time_str,
                time_display,
                level,
                tag,
                message,
                is_error,
                pid,
                tid,
            )
    except Exception as exc:
        print(f"WARNING: Android Package Log consumer {device_id} stopped: {exc}")
        try:
            if logcat_process.poll() is None:
                logcat_process.terminate()
        except Exception:
            pass

def package_pid_monitor():
    global active_package_pids
    while True:
        time.sleep(3)

        if active_platform != "android":
            with lock:
                for p in active_logcat_processes.values():
                    try:
                        p.terminate()
                    except Exception:
                        pass
                active_logcat_processes.clear()
                active_package_pids.clear()
            continue

        with lock:
            pkg = target_package_name
            devices_snapshot = list(connected_devices_info)

        if not pkg:
            with lock:
                for p in active_logcat_processes.values():
                    try:
                        p.terminate()
                    except Exception:
                        pass
                active_logcat_processes.clear()
                active_package_pids.clear()
            continue

        current_ids = {d['id'] for d in devices_snapshot}

        # Clean up disconnected devices
        with lock:
            for did in list(active_logcat_processes.keys()):
                if did not in current_ids:
                    try:
                        active_logcat_processes[did].terminate()
                    except Exception:
                        pass
                    active_logcat_processes.pop(did, None)
                    active_package_pids.pop(did, None)

        for device in devices_snapshot:
            did = device['id']
            try:
                res = subprocess.run([ADB_EXECUTABLE, '-s', did, 'shell', 'pidof', '-s', pkg],
                                     capture_output=True, text=True, creationflags=creation_flags)
                pid = res.stdout.strip()

                if not pid:
                    with lock:
                        if did in active_logcat_processes:
                            try:
                                active_logcat_processes[did].terminate()
                            except Exception:
                                pass
                            active_logcat_processes.pop(did, None)
                        active_package_pids.pop(did, None)
                    continue

                with lock:
                    proc = active_logcat_processes.get(did)
                    prev_pid = active_package_pids.get(did)

                restart = (pid != prev_pid) or (proc is None) or (proc.poll() is not None)

                if restart:
                    with lock:
                        if did in active_logcat_processes:
                            try:
                                active_logcat_processes[did].terminate()
                            except Exception:
                                pass
                        cmd = _android_logcat_stream_command(did, pid=pid)
                        proc = subprocess.Popen(
                            cmd,
                            stdout=subprocess.PIPE,
                            stderr=subprocess.STDOUT,
                            bufsize=1,
                            text=True,
                            encoding='utf-8',
                            errors='ignore',
                            creationflags=creation_flags,
                        )
                        active_logcat_processes[did] = proc
                        active_package_pids[did] = pid
                        _begin_package_log_stream(did)
                        threading.Thread(target=package_log_consumer, args=(did, proc), daemon=True).start()
            except Exception:
                with lock:
                    if did in active_logcat_processes:
                        try:
                            active_logcat_processes[did].terminate()
                        except Exception:
                            pass
                        active_logcat_processes.pop(did, None)
                    active_package_pids.pop(did, None)


def _package_log_ui_row(row):
    return {field: row.get(field, "") for field in PACKAGE_LOG_UI_FIELDS}


def _package_log_rows_after(since_seq):
    """Rows of the current stream with seq > since_seq, oldest first.

    The caller holds ``lock``.  The cache is ordered by seq, so this walks
    back only over the rows that are actually new.
    """
    rows = []
    for row in reversed(package_log_cache):
        if row.get('seq', 0) <= since_seq or row.get('stream') != package_log_stream_id:
            break
        rows.append(row)
    rows.reverse()
    return rows


def _emit_package_log_rows(rows, stream_id, to=None, gap=False, sync=False):
    """Send rows as ordered `package_log_delta` chunks; never skip a row."""
    chunk_size = max(1, PACKAGE_LOG_DELTA_CHUNK_ROWS)
    starts = range(0, len(rows), chunk_size) if rows else [0]
    for start in starts:
        chunk = rows[start:start + chunk_size]
        payload = {
            "stream": stream_id,
            "rows": [_package_log_ui_row(row) for row in chunk],
            "first_seq": chunk[0]['seq'] if chunk else 0,
            "last_seq": chunk[-1]['seq'] if chunk else 0,
            "gap": bool(gap and start == 0),
            "sync": bool(sync),
        }
        if to is not None:
            socketio.emit('package_log_delta', payload, to=to)
        else:
            socketio.emit('package_log_delta', payload)


def _bump_package_log_stream_locked():
    """Start a new UI stream.  The caller holds ``lock``."""
    global package_log_stream_id, package_log_last_emitted_seq
    package_log_stream_id += 1
    package_log_last_emitted_seq = package_log_seq
    return package_log_stream_id


def _emit_package_log_reset(stream_id=None):
    """Tell every client to drop its rows and follow the given stream."""
    with lock:
        if stream_id is None:
            stream_id = _bump_package_log_stream_locked()
        payload = {
            "stream": stream_id,
            "package_id": target_package_name,
            "session_id": active_package_log_session_id,
            "last_seq": package_log_seq,
        }
    socketio.emit('package_log_reset', payload)


def package_log_emitter():
    """Push only rows the clients have not received yet.

    Package Log has an independent UI pause; keep sending rows while the
    global event-validation pause is enabled.
    """
    while True:
        time.sleep(PACKAGE_LOG_DELTA_INTERVAL_SECONDS)
        _emit_pending_package_log_rows()
        _emit_package_log_db_status_if_changed()


_package_log_db_status_reported = (0, "")


def _emit_package_log_db_status_if_changed(force=False):
    """Tell the UI when history writes are failing or rows were given up."""
    global _package_log_db_status_reported
    status = (package_log_db_dropped_rows, package_log_db_last_error)
    if not force and status == _package_log_db_status_reported:
        return False
    _package_log_db_status_reported = status
    socketio.emit('package_log_db_status', {
        "dropped_rows": status[0],
        "error": status[1],
        "queued_rows": package_log_db_queue.qsize(),
    })
    return True


def _emit_pending_package_log_rows():
    """One emitter pass: send every row added since the previous pass."""
    global package_log_last_emitted_seq
    rows = []
    stream_id = 0
    with lock:
        if package_log_seq > package_log_last_emitted_seq:
            if target_package_name:
                rows = _package_log_rows_after(package_log_last_emitted_seq)
                stream_id = package_log_stream_id
            package_log_last_emitted_seq = package_log_seq
    if rows:
        _emit_package_log_rows(rows, stream_id)
    return len(rows)

# --- SOCKET HANDLERS ---
@socketio.on('change_tab')
def handle_change_tab(data): 
    # Sync logs for current tab on switch
    if data.get('tab_name') in {'Validator', 'DefaultAdEvents', 'Specific', 'AdRevenue'}:
        socketio.emit('profile_updated', _profile_payload(), to=request.sid)
    if data.get('tab_name') == 'LoadAds': socketio.emit('update_load_ads', list(load_ads_events))
    if data.get('tab_name') == 'LoadAdsExt': socketio.emit('update_load_ads_ext', list(load_ads_ext_events))
    if data.get('tab_name') == 'DefaultAdEvents': socketio.emit('update_default_ad_events', _default_ad_event_payload())
    if data.get('tab_name') == 'SdkCheck': _emit_sdk_check_results()
    if data.get('tab_name') == 'CallbackAd': socketio.emit('update_callback_ad_table', list(callback_ad_logs))
    if data.get('tab_name') == 'PriceRotation': socketio.emit('update_price_rotation_table', list(price_rotation_logs))

def _reset_runtime_for_platform_switch():
    global is_paused, validator_active, sdk_check_active, sdk_check_current_network, sdk_max_ios_pending_lines, sdk_max_ios_core_pending_lines
    global target_package_name, active_package_log_session_id
    global specific_event_name_filters, specific_event_params_filters
    global connected_devices_info, installation_id_state
    with lock:
        ios_readers_to_stop = set(active_ios_log_readers) | set(active_ios_log_processes)
    for device_id in ios_readers_to_stop:
        _stop_ios_log_reader(device_id)

    with lock:
        is_paused = False
        validator_active = False
        sdk_check_active = False
        sdk_check_search_list.clear()
        sdk_check_results.clear()
        sdk_check_input_list.clear()
        sdk_crashlytics_versions_by_package.clear()
        sdk_android_pid_package.clear()
        sdk_android_game_pids.clear()
        sdk_ios_firebase_by_process.clear()
        sdk_ios_game_process.clear()
        dependencies_log_state["sdk_text"] = ""
        sdk_check_expected_map.clear()
        sdk_check_runtime_state.clear()
        sdk_check_current_network = {}
        sdk_max_ios_pending_lines = {}
        sdk_max_ios_core_pending_lines = {}
        sdk_check_expected_order.clear()
        ios_device_missing_polls.clear()

        load_ads_events.clear(); unique_load_ads.clear()
        load_ads_ext_events.clear(); unique_load_ads_ext.clear()
        validator_results.clear(); validator_pending.clear()
        default_ad_event_hits.clear()
        default_ad_event_simple_hits.clear()
        specific_event_name_filters = []
        specific_event_params_filters = []
        specific_event_results.clear(); specific_event_pending.clear(); event_log_cache.clear()
        adrevenue_logs.clear(); adrevenue_rendered.clear(); adrevenue_pending.clear(); _clear_live_table_pending(); adrevenue_log_cache.clear()
        callback_ad_logs.clear(); incomplete_impression_logs.clear(); incomplete_inplayads_logs.clear(); incomplete_ios_adrevenue_logs.clear(); incomplete_ios_load_ads_ext_logs.clear(); incomplete_ios_max_load_ads_logs.clear(); incomplete_ios_event_logs.clear(); incomplete_android_event_logs.clear(); incomplete_adjust_adrevenue_logs.clear()
        price_rotation_logs.clear()
        package_log_cache.clear(); active_package_pids.clear(); active_ios_package_log_buffers.clear(); active_ios_package_log_frame_buffers.clear(); active_ios_package_log_stream_modes.clear()
        installation_id_state.clear()
        connected_devices_info = []
        target_package_name = ""
        _drain_package_log_db_queue()
        if active_package_log_session_id:
            _finish_package_log_session(active_package_log_session_id)
            active_package_log_session_id = None

        for state in recording_states.values():
            state["is_recording"] = False
            state["record_request_id"] = None

    socketio.emit('pause_status', {'is_paused': False})
    socketio.emit('validator_status', {'active': False})
    for tab, state in recording_states.items():
        socketio.emit('record_status', {
            "tab_name": tab,
            "is_recording": False,
            "current_sheet": state.get("current_sheet", "")
        })
    socketio.emit('update_load_ads', [])
    socketio.emit('update_load_ads_ext', [])
    socketio.emit('update_validator_table', [])
    socketio.emit('update_default_ad_events', _default_ad_event_payload())
    socketio.emit('update_specific_event_table', [])
    socketio.emit('update_adrevenue_table', [])
    socketio.emit('update_callback_ad_table', [])
    socketio.emit('update_price_rotation_table', [])
    _emit_package_log_reset()
    socketio.emit('device_status', {
        "platform": active_platform,
        "connected_devices": [],
        "message": _ios_device_status_message() if active_platform == "ios" else f"Waiting... (ADB: {ADB_EXECUTABLE})"
    })
    socketio.emit("installation_id_status", _build_installation_id_payload(""))
    socketio.emit('runtime_reset', {})
    _emit_sdk_check_results()

@socketio.on('set_platform')
def set_platform(data):
    global active_platform, platform_generation
    platform = (data or {}).get('platform', 'android')
    with lock:
        platform_changed = active_platform != ('ios' if platform == 'ios' else 'android')
        active_platform = 'ios' if platform == 'ios' else 'android'
        platform_generation += 1
    # A reconnect normally sends reset=false so the current platform's logs
    # survive.  If the client was holding a stale platform (for example after
    # a page reload while the backend was still on iOS), still perform the
    # platform transition reset; otherwise the old device list/readers can be
    # shown under the newly selected platform.
    if (data or {}).get('reset') or platform_changed:
        _reset_runtime_for_platform_switch()
    socketio.emit('platform_status', {'platform': active_platform})

@socketio.on('toggle_record')
def tr(data):
    tab_name = data.get('tab_name')
    if not tab_name or tab_name not in recording_states:
        return

    current_state = recording_states[tab_name]
    
    if not current_state["is_recording"]:
        name = str(data.get('sheet_name') or 'Log_Default').strip() or 'Log_Default'
        request_id = uuid.uuid4().hex
        # Start immediately. Sheet creation is best-effort and must never block the
        # Socket.IO handler while Apps Script is slow or unavailable.
        current_state.update({
            "is_recording": True,
            "current_sheet": name,
            "record_request_id": request_id,
        })
        socketio.emit('record_status', {
            "tab_name": tab_name,
            "is_recording": True,
            "current_sheet": name,
        })
        threading.Thread(
            target=_create_record_sheet_in_background,
            args=(tab_name, name, request_id),
            daemon=True,
        ).start()
    else:
        current_state["is_recording"] = False
        current_state["record_request_id"] = None
    
    # Emit status back with tab_name so UI knows which button to update
    if not current_state["is_recording"]:
        socketio.emit('record_status', {
            "tab_name": tab_name,
            "is_recording": False,
            "current_sheet": current_state["current_sheet"]
        })

@socketio.on('toggle_pause')
def tp(): 
    global is_paused
    is_paused = not is_paused
    socketio.emit('pause_status', {'is_paused': is_paused})

@socketio.on('clear_all_logs')
def cl():
    global sdk_check_active, sdk_check_current_network, sdk_max_ios_pending_lines, sdk_max_ios_core_pending_lines
    global target_package_name, active_package_log_session_id
    package_processes_to_stop = []
    with lock:
        load_ads_events.clear(); unique_load_ads.clear()
        load_ads_ext_events.clear(); unique_load_ads_ext.clear()
        validator_results.clear(); validator_pending.clear()
        default_ad_event_hits.clear()
        default_ad_event_simple_hits.clear()
        specific_event_results.clear(); specific_event_pending.clear(); event_log_cache.clear()
        adrevenue_logs.clear(); adrevenue_rendered.clear(); adrevenue_pending.clear(); _clear_live_table_pending(); callback_ad_logs.clear(); price_rotation_logs.clear()
        package_log_cache.clear()
        # Clean SDK check
        sdk_check_active = False
        sdk_check_results.clear()
        sdk_check_search_list.clear()
        sdk_check_input_list.clear()
        sdk_check_expected_map.clear()
        sdk_check_runtime_state.clear()
        sdk_check_current_network = {}
        sdk_check_expected_order.clear()
        sdk_max_ios_pending_lines = {}
        sdk_max_ios_core_pending_lines = {}
        incomplete_impression_logs.clear()
        incomplete_inplayads_logs.clear()
        incomplete_ios_adrevenue_logs.clear()
        incomplete_ios_load_ads_ext_logs.clear()
        incomplete_ios_max_load_ads_logs.clear()
        incomplete_ios_event_logs.clear()
        incomplete_android_event_logs.clear()
        incomplete_adjust_adrevenue_logs.clear()
        installation_id_state.clear()

        # Clear is also the end of the current Package Log capture. Stop the
        # Android logcat consumers and discard any iOS multiline/NUL frame so
        # their final buffered line cannot repopulate the just-cleared table.
        package_processes_to_stop = list(active_logcat_processes.values())
        active_logcat_processes.clear()
        active_package_pids.clear()
        active_ios_package_log_buffers.clear()
        active_ios_package_log_frame_buffers.clear()
        active_ios_package_log_stream_modes.clear()
        target_package_name = ""
        _drain_package_log_db_queue()
        if active_package_log_session_id:
            _finish_package_log_session(active_package_log_session_id)
            active_package_log_session_id = None

    for process in package_processes_to_stop:
        try:
            process.terminate()
        except Exception:
            pass
        
    socketio.emit('update_load_ads', [])
    socketio.emit('update_load_ads_ext', [])
    socketio.emit('update_validator_table', [])
    socketio.emit('update_default_ad_events', _default_ad_event_payload())
    socketio.emit('update_specific_event_table', [])
    socketio.emit('update_adrevenue_table', [])
    socketio.emit('update_callback_ad_table', [])
    socketio.emit('update_price_rotation_table', [])
    _emit_package_log_reset()
    socketio.emit("installation_id_status", _build_installation_id_payload(""))
    _emit_sdk_check_results()
    socketio.emit('clear_all_logs_complete', {})

@socketio.on('start_validation')
def val(p): 
    global required_params, validator_active
    required_params = p or []
    validator_active = True
    validator_results.clear(); validator_pending.clear()
    _clear_record_dedup("validator")
    socketio.emit('update_validator_table', [])
    socketio.emit('validator_status', {'active': True})

@socketio.on('stop_validation')
def stop_val():
    global validator_active
    validator_active = False
    socketio.emit('validator_status', {'active': False})

@socketio.on('update_specific_filter')
def usf(d):
    global specific_event_name_filters, specific_event_params_filters
    with lock:
        specific_event_name_filters = d.get('eventNames', [])
        specific_event_params_filters = d.get('params', [])
    _apply_specific_filter_and_emit()

@socketio.on('update_adrevenue_filter')
def uaf(_d=None):
    _apply_adrevenue_filter_and_emit()

@socketio.on('start_sdk_check')
def sdk_check(data):
    global sdk_check_search_list, sdk_check_results, sdk_check_input_list, sdk_check_active, sdk_check_expected_map, sdk_check_runtime_state, sdk_check_current_network, sdk_check_expected_order, sdk_max_ios_pending_lines, sdk_max_ios_core_pending_lines
    with lock:
        sdk_check_search_list = []
        sdk_check_results = {}
        sdk_check_input_list = []
        sdk_check_expected_map = {}
        sdk_check_runtime_state = {}
        sdk_check_current_network = {}
        sdk_check_expected_order = []
        sdk_max_ios_pending_lines = {}
        sdk_max_ios_core_pending_lines = {}
        sdk_crashlytics_versions_by_package.clear()
        sdk_android_pid_package.clear()
        sdk_android_game_pids.clear()
        sdk_ios_firebase_by_process.clear()
        sdk_ios_game_process.clear()
        lines = [line.rstrip('\r') for line in data.get('text', '').splitlines() if line.strip()]
        if lines:
            header_text = _normalize_sdk_network_name(lines[0])
            if header_text.startswith('adsnetwork') and ('adapter' in header_text or 'sdk' in header_text):
                for line in lines[1:]:
                    if _is_sdk_input_header_line(line):
                        continue
                    parsed = _parse_sdk_expected_line(line)
                    if not parsed:
                        continue
                    network = parsed["network"]
                    adapter = parsed["adapter"]
                    sdk = parsed["sdk"]
                    log_search = parsed["log_search"]
                    _register_sdk_expected(
                        network,
                        adapter=adapter,
                        sdk=sdk,
                        log_search=log_search,
                        source=parsed.get("source", ""),
                        match_network=parsed.get("match_network", ""),
                    )
            else:
                current_label = ""
                for line in lines:
                    if _is_sdk_input_header_line(line):
                        continue
                    search_item = _parse_sdk_search_pattern_line(line, current_label)
                    if search_item:
                        version = search_item.get("version", "")
                        field = search_item.get("field", "adapter")
                        adapter = version if field in {"adapter", "both"} else ""
                        sdk = version if field in {"sdk", "both"} else ""
                        _register_sdk_expected(
                            search_item["network"],
                            adapter=adapter,
                            sdk=sdk,
                            log_search=search_item["search_pattern"],
                            source=search_item.get("source", ""),
                            match_network=search_item.get("match_network", ""),
                        )
                        if search_item.get("source") != "cloudx":
                            sdk_check_search_list.append(search_item)
                        sdk_check_input_list.append(search_item)
                        continue

                    parsed = _parse_sdk_expected_line(line)
                    if parsed:
                        network = parsed["network"]
                        _register_sdk_expected(
                            network,
                            adapter=parsed["adapter"],
                            sdk=parsed["sdk"],
                            log_search=parsed["log_search"],
                            source=parsed.get("source", ""),
                            match_network=parsed.get("match_network", ""),
                        )
                        current_label = network
                        continue
                    current_label = line.strip()
                    sdk_check_input_list.append({"type": "label", "display_name": line})
        sdk_check_active = True
    _emit_sdk_check_results()


@socketio.on('stop_sdk_check')
def stop_sdk_check():
    global sdk_check_active, sdk_check_current_network, sdk_max_ios_pending_lines, sdk_max_ios_core_pending_lines
    with lock:
        sdk_check_active = False
        sdk_check_current_network = {}
        sdk_max_ios_pending_lines = {}
        sdk_max_ios_core_pending_lines = {}
    _emit_sdk_check_results()

@socketio.on('start_package_log')
def spl(d):
    global target_package_name, active_package_log_session_id
    global package_log_db_dropped_rows, _package_log_db_drop_logged_at
    pid = str((d or {}).get('package_id', '') or '').strip()
    for device_id in list(active_ios_package_log_frame_buffers):
        _flush_ios_package_log_frame_buffer(device_id)
    for device_id in list(active_ios_package_log_buffers):
        _flush_ios_package_log_buffer(device_id)
    with lock:
        # Do not let rows waiting behind a slow SQLite writer leak into the
        # next Package Log session. They belong to the capture being replaced.
        _drain_package_log_db_queue()
        if active_package_log_session_id:
            _finish_package_log_session(active_package_log_session_id)
            active_package_log_session_id = None
        target_package_name = pid
        if pid:
            active_package_log_session_id = _start_package_log_session(pid)
            # The "rows not saved" warning counts rows of the current session only.
            package_log_db_dropped_rows = 0
            _package_log_db_drop_logged_at = 0.0
        package_log_cache.clear()
        active_ios_package_log_buffers.clear()
        active_ios_package_log_frame_buffers.clear()
        active_ios_package_log_stream_modes.clear()
        # Bump inside the same lock that sets the new target, so the first
        # rows of the new capture already belong to the new stream.
        stream_id = _bump_package_log_stream_locked()
    _emit_package_log_reset(stream_id)


@socketio.on('package_log_sync')
def handle_package_log_sync(data):
    """Replay rows a (re)connecting client missed, from the server cache.

    A client sends the stream it follows and the last seq it holds.  A
    different stream means it must start over; rows older than the cache
    window are reported as a gap (they remain in SQLite history).
    """
    data = data or {}
    try:
        since_seq = max(int(data.get('since_seq') or 0), 0)
    except (TypeError, ValueError):
        since_seq = 0
    try:
        limit = int(data.get('limit') or PACKAGE_LOG_SERVER_CACHE_ROWS)
    except (TypeError, ValueError):
        limit = PACKAGE_LOG_SERVER_CACHE_ROWS
    limit = max(1, min(limit, PACKAGE_LOG_SERVER_CACHE_ROWS))
    with lock:
        stream_id = package_log_stream_id
        same_stream = data.get('stream') == stream_id
        if not same_stream:
            since_seq = 0
        rows = _package_log_rows_after(since_seq)
        gap = bool(rows) and since_seq > 0 and rows[0]['seq'] > since_seq + 1
        if len(rows) > limit:
            rows = rows[-limit:]
            gap = gap or since_seq > 0
        reset_payload = {
            "stream": stream_id,
            "package_id": target_package_name,
            "session_id": active_package_log_session_id,
            "last_seq": package_log_seq,
        }
    if not same_stream:
        socketio.emit('package_log_reset', reset_payload, to=request.sid)
    _emit_package_log_rows(rows, stream_id, to=request.sid, gap=gap, sync=True)
    if package_log_db_dropped_rows or package_log_db_last_error:
        socketio.emit('package_log_db_status', {
            "dropped_rows": package_log_db_dropped_rows,
            "error": package_log_db_last_error,
            "queued_rows": package_log_db_queue.qsize(),
        }, to=request.sid)

@socketio.on('refresh_request')
def refresh():
    socketio.emit('update_load_ads', list(load_ads_events))
    socketio.emit('update_load_ads_ext', list(load_ads_ext_events))
    socketio.emit('update_default_ad_events', _default_ad_event_payload())
    socketio.emit('update_callback_ad_table', list(callback_ad_logs)) # Ensure callback data is refreshed
    socketio.emit('update_price_rotation_table', list(price_rotation_logs))
    _emit_specific_event_snapshot(to=request.sid)
    _emit_validator_snapshot(to=request.sid)
    _emit_live_table_snapshots(request.sid)
    # ... trigger others ...

@socketio.on('connect')
def connect(): 
    with lock:
        default_ad_event_clients.add(request.sid)
    _emit_specific_event_snapshot(to=request.sid)
    _emit_validator_snapshot(to=request.sid)
    _emit_live_table_snapshots(request.sid)
    socketio.emit('pause_status', {'is_paused': is_paused})
    socketio.emit('validator_status', {'active': validator_active})
    socketio.emit('platform_status', {'platform': active_platform})
    socketio.emit('profile_updated', _profile_payload(), to=request.sid)
    socketio.emit('ios_os_trace_mode', {'on': _ios_os_trace_enabled()}, to=request.sid)
    socketio.emit('update_default_ad_events', _default_ad_event_payload())
    socketio.emit('update_price_rotation_table', list(price_rotation_logs))
    _emit_installation_id_state()
    # Sync recording buttons on connect
    for tab, state in recording_states.items():
        socketio.emit('record_status', {
            "tab_name": tab,
            "is_recording": state["is_recording"],
            "current_sheet": state["current_sheet"]
        })

@socketio.on('disconnect')
def disconnect():
    with lock:
        default_ad_event_clients.discard(request.sid)
        last_client_disconnected = not default_ad_event_clients
    if last_client_disconnected:
        _clear_default_ad_event_history()

# --- MAIN ---
def run_server(host="0.0.0.0", port=5008):
    # Lets the Services Checker (same machine) read this instance's SDK Check
    # results; a local test on another port never reads the official app.
    os.environ["EVENTINSPECTOR_MAIN_URL"] = f"http://127.0.0.1:{port}"
    _clear_default_ad_event_history()
    _normalize_remote_update_config()
    threading.Thread(target=_record_app_open_audit_once, daemon=True).start()
    _set_active_profile()
    _init_package_log_db()
    threading.Thread(target=device_manager, daemon=True).start()
    threading.Thread(target=android_installation_id_monitor, daemon=True).start()
    threading.Thread(target=_shared_device_names_loop, daemon=True).start()
    threading.Thread(target=package_log_emitter, daemon=True).start()
    threading.Thread(target=live_table_emitter, daemon=True).start()
    threading.Thread(target=package_pid_monitor, daemon=True).start()
    threading.Thread(target=_package_log_db_writer, daemon=True).start()
    threading.Thread(target=_package_log_maintenance_loop, daemon=True).start()

    def safe_print(msg):
        try:
            print(msg)
        except UnicodeEncodeError:
            try:
                print(msg.encode("utf-8", "ignore").decode("utf-8"))
            except Exception:
                logging.info(msg)

    safe_print("===================================================")
    safe_print("  Event Inspector Started")
    safe_print(f"  - Access: http://{host}:{port}")
    safe_print("===================================================")
    socketio.run(
        app,
        host=host,
        port=port,
        use_reloader=False,
        allow_unsafe_werkzeug=True
    )

if __name__ == '__main__':
    run_server(host="0.0.0.0", port=5008)
