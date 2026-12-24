#!/usr/bin/env python3
"""Lightweight harness for catching repeat regressions in EventInspector.

Run this before pushing changes:

    python3 tools/eventchecker_harness.py

The harness intentionally focuses on the brittle parts of the app:
- update manifest shape
- exact-match parsing contracts
- installation-id state transitions
- package-code mapping
- release payload/source sync for every build target

It does not start the UI or connect to devices.
"""

from __future__ import annotations

import argparse
import copy
import functools
import http.server
import io
import importlib.util
import json
import logging
import os
import re
import shutil
import hashlib
import plistlib
import subprocess
import sys
import tempfile
import threading
import time
import types
import zipfile
from dataclasses import dataclass
from pathlib import Path, PosixPath
from typing import Callable, Iterable, List
from urllib.parse import urlparse

from openpyxl import Workbook


ROOT = Path(__file__).resolve().parents[1]
CURRENT_RELEASE_VERSION = "2026-12-24-7-2.6.0-206017"
# Series and update code of the published manifest payload.  The update code
# is what installed apps compare (vSERIES(CODE) marker, manifest version tail).
CURRENT_RELEASE_SERIES = "2.6.0"
CURRENT_RELEASE_BUILD = 206017
ROLLBACK_SOURCE_BUILD = 56
# Version of the source being prepared.  It runs ahead of the published
# payload until the release gate regenerates the manifest from the committed
# source.  Users see "vSERIES (BUILD)"; the update code is
# MAJOR*100000 + MINOR*1000 + BUILD and only ever grows.
RELEASE_SOURCE_SERIES = "2.6.0"
RELEASE_SOURCE_BUILD = 17


def _update_code(series, build):
    major, minor, _patch = (int(part) for part in series.split("."))
    return major * 100000 + minor * 1000 + build


RELEASE_SOURCE_CODE = _update_code(RELEASE_SOURCE_SERIES, RELEASE_SOURCE_BUILD)
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import Log_checker as lc  # noqa: E402
# desktop_app only needs webview after main() starts; keep the harness usable
# in a plain Python environment that has not installed the UI dependency.
sys.modules.setdefault("webview", types.ModuleType("webview"))
import desktop_app as desktop  # noqa: E402


@dataclass
class HarnessResult:
    name: str
    passed: bool
    message: str = ""


def _reset_runtime_state() -> None:
    lc.active_platform = "android"
    lc.connected_devices_info = []
    lc.installation_id_state.clear()
    lc.sdk_check_runtime_state.clear()
    lc.sdk_check_expected_map.clear()
    lc.sdk_check_expected_order.clear()
    lc.sdk_check_search_list.clear()
    lc.sdk_check_current_network.clear()
    lc.is_paused = False
    lc.target_package_name = ""
    lc.package_log_cache.clear()
    lc.active_ios_package_log_buffers.clear()
    lc.active_ios_package_log_frame_buffers.clear()
    lc.active_ios_package_log_stream_modes.clear()
    lc.incomplete_android_event_logs.clear()
    lc.ios_device_missing_polls.clear()
    lc._clear_record_dedup()


def _assert(condition: bool, message: str) -> None:
    if not condition:
        raise AssertionError(message)


def _assert_equal(actual, expected, message: str) -> None:
    if actual != expected:
        raise AssertionError(f"{message}: expected={expected!r} actual={actual!r}")


def _sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _payload_path_candidates(manifest_path: Path, item: dict) -> List[Path]:
    rel_path = str(item.get("source_path") or item.get("path", "")).strip()
    if not rel_path:
        return []
    payload_dir = manifest_path.parent
    return [ROOT / rel_path, payload_dir / rel_path]


def _immutable_manifest_payloads(manifest: dict) -> dict[str, bytes]:
    """Load the exact Git blobs named by the manifest payload_ref.

    Update-flow tests must model what the client downloads.  Reading the
    mutable worktree here can mix uncommitted source changes with an older
    manifest hash and create a false repeated-download failure.
    """
    payload_ref = str(manifest.get("payload_ref") or "").strip()
    _assert(payload_ref, "manifest payload_ref is required for update-flow fixtures")
    payloads: dict[str, bytes] = {}
    for item in manifest.get("files") or []:
        rel_path = str(item.get("path") or "").strip()
        if not rel_path:
            continue
        try:
            payloads[rel_path] = subprocess.check_output(
                ["git", "show", f"{payload_ref}:{rel_path}"],
                cwd=str(ROOT),
            )
        except (OSError, subprocess.CalledProcessError) as exc:
            raise AssertionError(
                f"manifest payload blob is unavailable for {rel_path} at {payload_ref}: {exc}"
            ) from exc
    return payloads


def _valid_payload_urls(manifest_path: Path, rel_path: str, payload_path: Path) -> set[str]:
    repo_rel = payload_path.relative_to(ROOT).as_posix()
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    payload_ref = str(manifest.get("payload_ref") or "").strip()
    # The repository moved to indiezvn; trucbm URLs remain valid (redirected).
    return {
        url
        for owner in ("indiezvn", "trucbm")
        for url in (
            f"https://github.com/{owner}/Eventchecker/raw/{payload_ref}/{repo_rel}",
            f"https://raw.githubusercontent.com/{owner}/Eventchecker/{payload_ref}/{repo_rel}",
            f"https://cdn.jsdelivr.net/gh/{owner}/Eventchecker@{payload_ref}/{repo_rel}",
        )
    }


def _manifest_paths() -> List[Path]:
    candidates = [ROOT / "Updates_2_5" / "remote_manifest.json"]
    return [path for path in candidates if path.exists()]


def test_manifest_contract() -> None:
    manifests = _manifest_paths()
    _assert(manifests, "No release manifest files found")
    for manifest_path in manifests:
        data = json.loads(manifest_path.read_text(encoding="utf-8"))
        _assert("version" in data and str(data["version"]).strip(), f"{manifest_path.name} missing version")
        payload_ref = str(data.get("payload_ref") or "").strip().lower()
        _assert(re.fullmatch(r"[0-9a-f]{40}", payload_ref) is not None, f"{manifest_path.name} payload_ref must be an immutable Git SHA")
        files = data.get("files") or []
        _assert(files, f"{manifest_path.name} missing files list")
        log_checker_files = [item for item in files if str(item.get("path", "")).strip() == "Log_checker.py"]
        _assert(log_checker_files, f"{manifest_path.name} missing Log_checker.py payload")
        for item in files:
            _assert(str(item.get("path", "")).strip(), f"{manifest_path.name} contains file entry without path")
            _assert(str(item.get("url", "")).strip(), f"{manifest_path.name} contains file entry without url")
            _assert(str(item.get("sha256", "")).strip(), f"{manifest_path.name} contains file entry without sha256")
            for url in [item.get("url"), *(item.get("urls") or [])]:
                _assert(payload_ref in str(url), f"{manifest_path.name} payload URL is not pinned: {url}")
                _assert("/main/" not in str(url) and "@main/" not in str(url), f"{manifest_path.name} payload URL is mutable: {url}")


def test_manifest_payload_integrity() -> None:
    manifests = _manifest_paths()
    _assert(manifests, "No release manifest files found")
    for manifest_path in manifests:
        data = json.loads(manifest_path.read_text(encoding="utf-8"))
        immutable_payloads = _immutable_manifest_payloads(data)
        for item in data.get("files") or []:
            rel_path = str(item.get("path", "")).strip()
            if not rel_path:
                continue
            candidates = _payload_path_candidates(manifest_path, item)
            payload_path = next((candidate for candidate in candidates if candidate.exists()), None)
            _assert(payload_path is not None, f"{manifest_path.name} payload missing for {rel_path}")

            expected_sha = str(item.get("sha256", "")).strip().lower()
            payload_bytes = immutable_payloads.get(rel_path)
            _assert(payload_bytes is not None, f"{manifest_path.name} Git payload missing for {rel_path}")
            actual_sha = hashlib.sha256(payload_bytes).hexdigest().lower()
            _assert_equal(actual_sha, expected_sha, f"{manifest_path.name} sha mismatch for {rel_path} at payload_ref")

            valid_urls = _valid_payload_urls(manifest_path, rel_path, payload_path)
            url = str(item.get("url", "")).strip()
            _assert(
                url in valid_urls,
                f"{manifest_path.name} url points outside {manifest_path.parent.name} for {rel_path}: {url}",
            )
            for extra_url in item.get("urls") or []:
                extra_url = str(extra_url).strip()
                _assert(
                    extra_url in valid_urls,
                    f"{manifest_path.name} urls entry points outside {manifest_path.parent.name} for {rel_path}: {extra_url}",
                )


def test_canonical_update_channel_contract() -> None:
    """Keep checks on the single v250 channel with immutable payloads."""
    import remote_update as updater

    _assert_equal(updater.CHANNEL_ID, "v250", "current updater channel changed")
    _assert_equal(tuple(updater.KNOWN_CHANNELS), ("v250",), "current updater must have one channel")
    _assert_equal(updater.CONFIG_FILENAME, "remote_update_config_v250.json", "current updater config changed")
    _assert_equal(updater.STATE_FILENAME, "update_state_v250.json", "current updater state changed")
    _assert_equal(updater.UPDATES_DIRNAME, "updates_v250", "current updater payload directory changed")

    config_path = ROOT / "remote_update_config_v250.json"
    config = json.loads(config_path.read_text(encoding="utf-8"))
    _assert(
        config.get("manifest_url") in updater.DEFAULT_MANIFEST_URLS,
        "current manifest URL must use the canonical main/v250 URL set",
    )
    _assert_equal(
        set(config.get("manifest_urls") or []),
        set(updater.DEFAULT_MANIFEST_URLS),
        "current manifest URL fallbacks changed",
    )
    _assert_equal(config.get("min_interval_sec"), 0, "current updater must check without a stale throttle")

    manifest_path = ROOT / "Updates_2_5" / "remote_manifest.json"
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    payload_ref = str(manifest.get("payload_ref") or "").strip().lower()
    _assert(re.fullmatch(r"[0-9a-f]{40}", payload_ref) is not None, "current payload ref must be an immutable Git SHA")
    for item in manifest.get("files") or []:
        urls = [item.get("url"), *(item.get("urls") or [])]
        _assert(
            all(payload_ref in str(url) and "/main/" not in str(url) and "@main/" not in str(url) for url in urls if url),
            f"current release payload must use immutable ref {payload_ref}: {item.get('path')}",
        )


def test_package_code_mapping() -> None:
    expected = {
        "com.indiez.nonogram": "NG",
        "com.indiez.train.miner": "TM",
        "com.indiez.idletycoon.horse.racing": "HR",
        "com.indiez.solitaire.word.card.puzzle": "SW",
        "com.nostel.dot.line.puzzle": "KN",
        "com.nostel.parking.car": "CP",
        "com.afk.idle.cat.food.restaurent": "CR",
        "tap.monster.block.away": "TP",
    }
    for package_id, game_code in expected.items():
        _assert_equal(lc._game_code_for_package(package_id), game_code, f"wrong game code for {package_id}")
    _assert_equal(lc._game_code_for_package("com.example.unknown"), "Unknown", "unknown package should stay Unknown")


def test_package_log_presets_contract() -> None:
    """Package Log Quick Select must come from the editable JSON catalog."""
    preset_path = ROOT / "package_log_presets.json"
    raw = json.loads(preset_path.read_text(encoding="utf-8"))
    presets = lc._sanitize_package_log_presets(raw)
    _assert_equal(len(presets), 8, "package preset catalog entry count changed")
    _assert(
        any(item.get("android", {}).get("id") == "com.indiez.nonogram" for item in presets),
        "package preset catalog lost the NG Android entry",
    )
    _assert(
        any(item.get("ios", {}).get("id") == "CatRestaurant" for item in presets),
        "package preset catalog lost the CatRestaurant iOS entry",
    )

    source = (ROOT / "Log_checker.py").read_text(encoding="utf-8")
    for needle in (
        "package_log_presets.json",
        "PACKAGE_LOG_PRESETS_REMOTE_URLS",
        "@app.get('/api/package-log-presets')",
        "packageQuickSelectList",
        "reloadPackagePresetsBtn?.addEventListener('click', () => loadPackageLogPresets(true))",
    ):
        _assert(needle in source, f"Package Log dynamic catalog contract missing: {needle}")

    for build_script in (
        ROOT / "build" / "macos" / "build_macos.sh",
        ROOT / "build" / "windows" / "build_portable.bat",
        ROOT / "build" / "windows" / "build_windows.bat",
    ):
        _assert(
            "package_log_presets.json" not in build_script.read_text(encoding="utf-8", errors="ignore"),
            f"{build_script.name} must not bundle package_log_presets.json",
        )


def test_installation_id_state_machine() -> None:
    _reset_runtime_state()
    device_id = "device-1"

    lc._update_installation_id_runtime(device_id, package_id="com.indiez.nonogram", installation_id="id-old", force_emit=True)
    _assert_equal(lc.installation_id_state[device_id]["installation_id"], "id-old", "initial installation id not stored")

    lc._update_installation_id_runtime(device_id, package_id="com.indiez.nonogram", installation_id="id-old-2")
    _assert_equal(lc.installation_id_state[device_id]["installation_id"], "id-old-2", "same package should accept the newest installation id")

    lc._update_installation_id_runtime(device_id, package_id="com.nostel.parking.car", installation_id="", force_emit=True)
    _assert_equal(lc.installation_id_state[device_id]["installation_id"], "", "package switch should clear stale installation id")
    _assert_equal(lc.installation_id_state[device_id]["game_code"], "CP", "package switch should refresh game code")

    lc._update_installation_id_runtime(device_id, package_id="com.nostel.parking.car", installation_id="id-new", force_emit=True)
    _assert_equal(lc.installation_id_state[device_id]["installation_id"], "id-new", "new package should accept a fresh installation id")


def test_installation_id_log_parsing() -> None:
    _reset_runtime_state()
    device_id = "device-2"

    original_get_package = lc._get_android_foreground_package
    try:
        lc._get_android_foreground_package = lambda _device_id: "com.indiez.nonogram"
        lc.process_installation_id_log(
            '16:31:37.056 SS S21 Unity 07-02 16:31:37.056  3425  3954 I Unity   : [Firebase] FirebaseInstallationIdPostInitHandler->_DebugInstallationId: {"idTask":{"idTask.IsFaulted":false,"idTask.Result":"d_vP_hhkSc2Z2c1b215kBR"}}',
            device_id,
        )
        _assert_equal(lc.installation_id_state[device_id]["installation_id"], "d_vP_hhkSc2Z2c1b215kBR", "json installation id log not parsed")

        lc._get_android_foreground_package = lambda _device_id: "com.nostel.parking.car"
        lc.process_installation_id_log("18:11:37.095\tUnity\tInstallations id fg88SZWfT6e_L4CxDX04Gp", device_id)
        _assert_equal(lc.installation_id_state[device_id]["installation_id"], "fg88SZWfT6e_L4CxDX04Gp", "plain installation id log not parsed")
        _assert_equal(lc.installation_id_state[device_id]["game_code"], "CP", "installation id log should follow active package")
    finally:
        lc._get_android_foreground_package = original_get_package


def test_sdk_exact_contracts() -> None:
    _reset_runtime_state()
    android_line = "Initializing Firebase Crashlytics 20.0.5"
    ios_line = "[Firebase/Crashlytics] Version 12.12.0"
    _assert("Initializing Firebase Crashlytics 20.0.5" in android_line, "android crashlytics contract changed")
    _assert("[Firebase/Crashlytics] Version 12.12.0" in ios_line, "ios crashlytics contract changed")
    _assert_equal(lc._extract_sdk_comparable_version(android_line), "20.0.5", "android crashlytics version should stay exact")
    _assert_equal(lc._extract_sdk_comparable_version(ios_line), "12.12.0", "ios crashlytics version should stay exact")


def test_sdk_check_crashlytics_only_game_package() -> None:
    """SDK Check Android: Crashlytics version from the game, not Samsung Game Launcher, other apps or other known games."""
    saved = (lc.active_platform, lc.connected_devices_info, lc.sdk_check_active, lc.sdk_check_expected_map,
             lc.sdk_check_expected_order, lc.sdk_check_runtime_state, lc.sdk_check_current_network,
             lc.target_package_name, dict(lc.installation_id_state), lc._emit_sdk_check_results)
    emitted = []
    dev = "R5CR1282PAK"
    game = next(iter(lc.ANDROID_PACKAGE_GAME_CODES))

    def line(version, package, pid="4442"):
        return f"12-01 15:53:26.283  {pid}  {pid} I FirebaseCrashlytics: Initializing Firebase Crashlytics {version} for {package}"

    def ad_line(pid):
        return f"12-01 15:53:27.100  {pid}  {pid} I IntegrationHelper: --------------- AppLovin --------------"

    def shown():
        block = lc.sdk_check_runtime_state.get(dev, {}).get("firebasecrashlytics") or {}
        return block.get("sdk_version", "")

    try:
        lc.active_platform = "android"
        lc.connected_devices_info = []
        lc.sdk_check_active = True
        lc.sdk_check_expected_map = {}
        lc.sdk_check_expected_order = []
        lc.sdk_check_runtime_state = {}
        lc.sdk_check_current_network = {}
        lc.target_package_name = ""
        lc._emit_sdk_check_results = lambda: emitted.append(1)
        lc.sdk_crashlytics_versions_by_package.clear()
        lc.sdk_android_pid_package.clear()
        lc.sdk_android_game_pids.clear()
        lc.installation_id_state.clear()
        lc.installation_id_state[dev] = {"package_id": "com.sec.android.app.launcher"}

        other_game = list(lc.ANDROID_PACKAGE_GAME_CODES)[1]
        lc._process_sdk_check_line(line("18.2.13", "com.samsung.android.game.gamehome", "1001"), dev)
        lc._process_sdk_check_line(line("21.1.0", "com.urbanvpn.android", "1002"), dev)
        # Another known game started in the background (e.g. by a push) before the game under test runs.
        lc._process_sdk_check_line(line("19.9.9", other_game, "1003"), dev)
        _assert_equal(shown(), "", "Game Launcher / other apps / other known games must not fill Firebase Crashlytics")
        lc._process_sdk_check_line(line("20.1.1", game, "4442"), dev)
        _assert_equal(shown(), "", "the game's Crashlytics waits until its process prints ad-network lines")
        lc._process_sdk_check_line(ad_line("4442"), dev)
        _assert_equal(shown(), "20.1.1", "the game's Crashlytics shows once its process prints ad-network lines")
        lc._process_sdk_check_line(line("18.2.13", "com.samsung.android.game.gamehome", "1001"), dev)
        lc._process_sdk_check_line(line("19.9.9", other_game, "1003"), dev)
        _assert_equal(shown(), "20.1.1", "later lines from other apps must not replace the game's version")

        # A game not in the project list: shown once it is the app in the foreground.
        lc.sdk_check_runtime_state = {}
        lc.sdk_check_current_network = {}
        lc.sdk_crashlytics_versions_by_package.clear()
        lc.sdk_android_pid_package.clear()
        lc.sdk_android_game_pids.clear()
        lc._process_sdk_check_line(line("20.0.4", "com.example.newgame", "5555"), dev)
        _assert_equal(shown(), "", "an unknown app in the background must not fill the row")
        lc._update_installation_id_runtime(dev, package_id="com.example.newgame")
        _assert_equal(shown(), "20.0.4", "the foreground game's version must show when it comes to the front")

        # Package Log target wins.
        lc.target_package_name = "com.example.other"
        lc._process_sdk_check_line(line("19.0.0", "com.example.other"), dev)
        _assert_equal(shown(), "19.0.0", "the Package Log game must win")

        # Lines without "for <package>" keep the old behaviour.
        lc.target_package_name = ""
        lc.sdk_check_runtime_state = {}
        lc._process_sdk_check_line("I FirebaseCrashlytics: Initializing Firebase Crashlytics 20.0.5", dev)
        _assert_equal(shown(), "20.0.5", "a line without a package must still be read")
    finally:
        (lc.active_platform, lc.connected_devices_info, lc.sdk_check_active, lc.sdk_check_expected_map,
         lc.sdk_check_expected_order, lc.sdk_check_runtime_state, lc.sdk_check_current_network,
         lc.target_package_name) = saved[:8]
        lc.installation_id_state.clear()
        lc.installation_id_state.update(saved[8])
        lc._emit_sdk_check_results = saved[9]
        lc.sdk_crashlytics_versions_by_package.clear()
        lc.sdk_android_pid_package.clear()
        lc.sdk_android_game_pids.clear()


def test_sdk_check_integration_versions_stay_with_their_network() -> None:
    """LevelPlay version lines carry no network name: a lost header must not give them to the network above."""
    saved = (lc.active_platform, lc.connected_devices_info, lc.sdk_check_active, lc.sdk_check_expected_map,
             lc.sdk_check_expected_order, lc.sdk_check_runtime_state, lc.sdk_check_current_network,
             lc._emit_sdk_check_results)
    dev = "levelplay-device"

    def ios_log():
        # Order and wording of Nonogram 4.1.0 on a real iPhone (Ogury and Voodoo share 5.10.0).
        lines = []
        for name, sdk, adapter in (("Ogury", "5.4.0", "5.10.0"), ("Pangle", "8.5.0.6", "5.45.0"), ("Verve", "3.10.1", "5.9.0"),
                                   ("Voodoo", "4.31.1", "5.10.0"), ("Yandex", "", ""), ("YSO", "1.2.1", "5.2.0")):
            lines.append(f"IntegrationHelper --------------- {name} --------------")
            lines += ([f"IntegrationHelper Adapter VERIFIED", f"IntegrationHelper SDK - Version {sdk} - VERIFIED",
                       f"IntegrationHelper Adapter - Version {adapter} - VERIFIED"] if sdk else
                      ["IntegrationHelper Adapter *** MISSING ***", f"IntegrationHelper {name} *** NOT VERIFIED ***"])
        return lines

    def android_log():
        lines = []
        for name, sdk, adapter in (("Ogury", "6.2.0", "5.7.0"), ("Verve", "3.7.1", "5.11.0"), ("Voodoo", "4.29.3", "5.12.0"),
                                   ("Smaato", "", ""), ("YSO", "1.2.0", "5.10.0")):
            lines.append(f"I IntegrationHelper: --------------- {name} --------------")
            lines += ([f"I IntegrationHelper: SDK Version - {sdk}", f"I IntegrationHelper: Adapter Version - {adapter}",
                       f"I IntegrationHelper: >>>> {name} - VERIFIED"] if sdk else
                      ["E IntegrationHelper: Adapter - MISSING", f"E IntegrationHelper: >>>> {name} - NOT VERIFIED"])
        return lines

    def read(lines):
        lc.sdk_check_runtime_state = {}
        lc.sdk_check_current_network = {}
        for text in lines:
            lc._process_sdk_check_line(text, dev)
        return {key: (block.get("sdk_version", ""), block.get("adapter_version", ""), bool(block.get("adapter_missing")))
                for key, block in lc.sdk_check_runtime_state.get(dev, {}).items()}

    try:
        lc.connected_devices_info = []
        lc.sdk_check_active = True
        lc.sdk_check_expected_map = {}
        lc.sdk_check_expected_order = []
        lc._emit_sdk_check_results = lambda: None
        for platform, lines, voodoo in (("ios", ios_log(), ("4.31.1", "5.10.0", False)), ("android", android_log(), ("4.29.3", "5.12.0", False))):
            lc.active_platform = platform
            full = read(lines)
            _assert_equal(full["voodoo"], voodoo, f"{platform}: Voodoo reads the versions of its own block")
            _assert_equal(read(lines + lines), full, f"{platform}: opening the game again reads every block again")
            for index, lost in enumerate(lines):
                for network, values in read(lines[:index] + lines[index + 1:]).items():
                    for value, own in zip(values, full[network]):
                        _assert(not value or value == own, f"{platform}: losing {lost!r} gave {network} a version of another network: {values}")
            no_versions = [text for i, text in enumerate(lines) if not ("Voodoo" in "".join(lines[max(0, i - 3):i]) and "ersion" in text)]
            _assert_equal(read(no_versions)["voodoo"], ("", "", False), f"{platform}: Voodoo without version lines has no version")
        lc.active_platform = "ios"
        updated = [text.replace("5.10.0", "5.11.0") for text in ios_log()]
        _assert_equal(read(ios_log() + updated)["voodoo"][1], "5.11.0", "a newer build replaces the version")
    finally:
        (lc.active_platform, lc.connected_devices_info, lc.sdk_check_active, lc.sdk_check_expected_map,
         lc.sdk_check_expected_order, lc.sdk_check_runtime_state, lc.sdk_check_current_network,
         lc._emit_sdk_check_results) = saved


def test_sdk_check_ios_firebase_only_game_process() -> None:
    """SDK Check iOS: Firebase versions come from the game's process, not other apps in the syslog."""
    saved = (lc.active_platform, lc.connected_devices_info, lc.sdk_check_active, lc.sdk_check_expected_map,
             lc.sdk_check_expected_order, lc.sdk_check_runtime_state, lc.sdk_check_current_network,
             lc.target_package_name, lc._emit_sdk_check_results)
    dev = "00008020-IPAD"

    def line(process, text):
        return f"Dec 14 10:00:00 Ipad-Air {process}(UnityFramework)[2281] <Notice>: {text}"

    def shown():
        state = lc.sdk_check_runtime_state.get(dev, {})
        return tuple((state.get(key) or {}).get("sdk_version", "") for key in ("firebaseanalytics", "firebasecrashlytics"))

    try:
        lc.active_platform = "ios"
        lc.connected_devices_info = []
        lc.sdk_check_active = True
        lc.sdk_check_expected_map = {}
        lc.sdk_check_expected_order = []
        lc.sdk_check_runtime_state = {}
        lc.sdk_check_current_network = {}
        lc.target_package_name = ""
        lc._emit_sdk_check_results = lambda: None
        lc.sdk_ios_firebase_by_process.clear()
        lc.sdk_ios_game_process.clear()
        _assert_equal(lc._ios_log_process_name(line("TrainIdle", "x")), "TrainIdle", "iOS syslog process name")
        _assert_equal(lc._ios_log_process_name("2026-12-14 10:52:01.977 backboardd{Plugin}[70] <DEBUG>: x"), "backboardd",
                      "pymobiledevice3 syslog process name")

        other = [line("OtherGame", "[Firebase/Crashlytics] Version 11.15.0"),
                 line("OtherGame", "11.15.0 - [FirebaseAnalytics][I-ACS023007] Analytics v.11.15.0 started")]
        for text in other:
            lc._process_sdk_check_line(text, dev)
        _assert_equal(shown(), ("", ""), "another app's Firebase must not fill the rows before the game runs")

        # The game prints Firebase before the ad SDKs; its ad lines make it the game process.
        lc._process_sdk_check_line(line("TrainIdle", "[Firebase/Crashlytics] Version 12.19.0"), dev)
        lc._process_sdk_check_line(line("TrainIdle", "12.19.0 - [FirebaseAnalytics][I-ACS023007] Analytics v.12.19.0 started"), dev)
        _assert_equal(shown(), ("", ""), "Firebase waits until the process is known to be the game")
        lc._process_sdk_check_line(line("TrainIdle", "IntegrationHelper --------------- AppLovin --------------"), dev)
        _assert_equal(shown(), ("12.19.0", "12.19.0"), "the game's Firebase versions show once its ad SDK lines appear")
        for text in other:
            lc._process_sdk_check_line(text, dev)
        _assert_equal(shown(), ("12.19.0", "12.19.0"), "a later line from another app must not replace the game's version")

        # The Package Log target (iOS: the process name) counts as the game at once.
        lc.sdk_check_runtime_state = {}
        lc.sdk_ios_game_process.clear()
        lc.target_package_name = "HorseRacing"
        lc._process_sdk_check_line(line("HorseRacing", "[Firebase/Crashlytics] Version 12.6.0"), dev)
        _assert_equal(shown()[1], "12.6.0", "the Package Log game's Firebase must show")
    finally:
        (lc.active_platform, lc.connected_devices_info, lc.sdk_check_active, lc.sdk_check_expected_map,
         lc.sdk_check_expected_order, lc.sdk_check_runtime_state, lc.sdk_check_current_network,
         lc.target_package_name, lc._emit_sdk_check_results) = saved
        lc.sdk_ios_firebase_by_process.clear()
        lc.sdk_ios_game_process.clear()


def test_cloudx_sdk_adapter_metadata() -> None:
    original_platform = lc.active_platform
    original_devices = lc.connected_devices_info
    original_sdk_active = lc.sdk_check_active
    original_search_list = list(lc.sdk_check_search_list)
    try:
        lc.active_platform = "android"
        lc.connected_devices_info = []
        lc.sdk_check_active = True
        lc.sdk_check_expected_map = {}
        lc.sdk_check_expected_order = []
        lc.sdk_check_runtime_state = {}
        lc.sdk_check_current_network = {}

        labels = [
            ("Digital Turbine (fyber) - Cloudx", "Fyber", "1.0.0"),
            ("InMobi - Cloudx", "InMobi", "2.0.0"),
            ("Liftoff Monetization (vungle) - Cloudx", "Vungle", "3.0.0"),
            ("Meta Audience Network - Cloudx", "Meta", "4.0.0"),
            ("Mintegral - Cloudx", "Mintegral", "5.0.0"),
            ("Mobilefuse - Cloudx", "Mobilefuse", "6.0.0"),
            ("Moloco - Cloudx", "Moloco", "7.0.0"),
            ("Pangle - Cloudx", "Pangle", "8.0.0"),
            ("UnityAds - Cloudx", "Unity", "9.0.0"),
            ("Verve / Pubnative - Cloudx", "Pubnative", "10.0.0"),
            ("TaurusX - Cloudx", "TaurusX", "11.0.0"),
        ]

        cloudx_parsed = lc._parse_sdk_expected_line("CloudX\t4.5.0\t4.5.0")
        _assert(cloudx_parsed is not None, "CloudX network label not accepted")
        _assert_equal(cloudx_parsed.get("source"), "", "CloudX must not be treated as a - Cloudx row")
        lc._register_sdk_expected("CloudX", adapter="4.5.0", sdk="4.5.0")
        cloudx_http_log = (
            '08-14 17:18:30.818 D CloudX [CloudXHttpClient] '
            '[{"sdk":{"sdkVersion":"4.5.0","pluginVersion":"unity-4.5.0"}}]'
        )
        _assert(
            lc._process_sdk_cloudx_http_metadata_line(cloudx_http_log, "cloudx-device"),
            "CloudX telemetry log was not parsed",
        )
        cloudx_state = lc.sdk_check_runtime_state["cloudx-device"]["cloudx"]
        _assert_equal(cloudx_state.get("adapter_version"), "4.5.0", "CloudX plugin version was not normalized")
        _assert_equal(cloudx_state.get("sdk_version"), "4.5.0", "CloudX SDK version was not parsed")
        _assert(
            not lc._process_sdk_cloudx_http_metadata_line(
                '[CloudXHttpClientExtra] [{"sdk":{"sdkVersion":"9.9.9","pluginVersion":"unity-9.9.9"}}]',
                "cloudx-device",
            ),
            "CloudX parser must require the exact CloudXHttpClient marker",
        )
        suffix_state = lc.sdk_check_runtime_state["cloudx-device"].get("mintegralcloudx")
        _assert(not suffix_state, "CloudX telemetry must not update a - Cloudx network")

        for display_name, _, expected_version in labels:
            parsed = lc._parse_sdk_expected_line(display_name)
            _assert(parsed is not None, f"Cloudx network label not accepted: {display_name}")
            _assert_equal(parsed.get("source"), "cloudx", f"Cloudx source missing for {display_name}")
            lc._register_sdk_expected(
                display_name,
                adapter=expected_version,
                source=parsed.get("source", ""),
                match_network=parsed.get("match_network", ""),
            )

        for _, actual_name, actual_version in labels:
            line = (
                "*[AdapterMetadataResolver] Discovered adapter metadata: "
                f"network={actual_name}, adapterVersion={actual_version},*"
            )
            lc._process_sdk_cloudx_adapter_metadata_line(line, "cloudx-device")

        _assert_equal(len(lc.sdk_check_expected_map), len(labels) + 1, "Cloudx network count mismatch")
        for display_name, _, expected_version in labels:
            expected_key = lc._normalize_sdk_network_name(display_name)
            actual = lc.sdk_check_runtime_state["cloudx-device"][expected_key]["adapter_version"]
            _assert_equal(actual, expected_version, f"Cloudx adapter version mismatch for {display_name}")

        cloudx_native_versions = {
            "digitalturbinefybercloudx": "8.4.7",
            "inmobicloudx": "11.4.0",
            "liftoffmonetizationvunglecloudx": "7.7.7",
            "metaaudiencenetworkcloudx": "6.22.0",
            "mintegralcloudx": "17.1.71",
            "mobilefusecloudx": "1.11.0",
            "molococloudx": "4.11.0",
            "panglecloudx": "8.2.0.4",
            "unityadscloudx": "4.19.0",
            "vervepubnativecloudx": "3.9.0",
            "taurusxcloudx": "1.18.3",
        }
        cloudx_actual_names = {
            "digitalturbinefybercloudx": "Fyber",
            "inmobicloudx": "InMobi",
            "liftoffmonetizationvunglecloudx": "Vungle",
            "metaaudiencenetworkcloudx": "Meta",
            "mintegralcloudx": "Mintegral",
            "mobilefusecloudx": "Mobilefuse",
            "molococloudx": "Moloco",
            "panglecloudx": "Pangle",
            "unityadscloudx": "Unity",
            "vervepubnativecloudx": "Pubnative",
            "taurusxcloudx": "TaurusX",
        }
        for expected_key, native_version in cloudx_native_versions.items():
            lc.sdk_check_expected_map[expected_key]["sdk"] = native_version

        mintegral_key = lc._normalize_sdk_network_name("Mintegral - Cloudx")
        lc._process_sdk_cloudx_adapter_metadata_line(
            "08-14 15:26:50.991 com.indiez.nonogram 20641 20791 D CloudX "
            "[AdapterMetadataResolver] Discovered adapter metadata: "
            "network=Mintegral, adapterVersion=17.1.71.0, "
            "networkSdkVersion=17.1.71, minimumSdkVersion=4.2.0, "
            "minimumSdkVersionCode=4002000, adapterApiVersion=1, extras=Bundle[]",
            "cloudx-device",
        )
        mintegral_cloudx_state = lc.sdk_check_runtime_state["cloudx-device"][mintegral_key]
        _assert_equal(mintegral_cloudx_state.get("adapter_version"), "17.1.71.0", "Mintegral Cloudx adapter version mismatch")
        _assert_equal(mintegral_cloudx_state.get("native_version"), "17.1.71", "Mintegral Cloudx native version was not parsed")

        for expected_key, native_version in cloudx_native_versions.items():
            display_name = lc.sdk_check_expected_map[expected_key]["display_name"]
            lc._process_sdk_cloudx_adapter_metadata_line(
                f"[AdapterMetadataResolver] Discovered adapter metadata: network={cloudx_actual_names[expected_key]}, "
                f"adapterVersion=1.0.0, networkSdkVersion={native_version}, minimumSdkVersion=1.0.0",
                "cloudx-native-device",
            )
            _assert_equal(
                lc.sdk_check_runtime_state["cloudx-native-device"][expected_key].get("native_version"),
                native_version,
                f"Cloudx native version mismatch for {display_name}",
            )

        emitted = []
        original_emit = lc.socketio.emit
        try:
            lc.connected_devices_info = [{"id": "cloudx-native-device", "name": "CloudX device"}]
            lc.socketio.emit = lambda event, payload: emitted.append((event, payload))
            lc._emit_sdk_check_results()
        finally:
            lc.socketio.emit = original_emit
        emitted_rows = next(payload for event, payload in emitted if event == "update_sdk_check_table")
        native_rows = [row for row in emitted_rows if row.get("display_text", "").startswith("Native Version")]
        _assert_equal(len(native_rows), len(cloudx_native_versions), "Cloudx native result row count changed")
        _assert(all(row.get("status") == "PASSED" for row in native_rows), "Cloudx native result must pass matching versions")

        lc._process_sdk_cloudx_adapter_metadata_line(
            "[AdapterMetadataResolver] Discovered adapter metadata: "
            "network=Mintegral, adapterVersion=17.1.71.0, networkSdkVersion=17.1.70",
            "cloudx-native-device",
        )
        emitted = []
        original_emit = lc.socketio.emit
        try:
            lc.socketio.emit = lambda event, payload: emitted.append((event, payload))
            lc._emit_sdk_check_results()
        finally:
            lc.socketio.emit = original_emit
        emitted_rows = next(payload for event, payload in emitted if event == "update_sdk_check_table")
        mintegral_native_rows = [
            row for row in emitted_rows
            if row.get("display_text", "").startswith("Native Version")
            and "17.1.70" in row.get("display_text", "")
        ]
        _assert_equal(len(mintegral_native_rows), 1, "Mintegral Cloudx native mismatch row missing")
        _assert_equal(mintegral_native_rows[0].get("status"), "FAILED", "wrong Cloudx native version must fail")

        lc._register_sdk_expected("Mintegral", adapter="5.0.0", sdk="17.1.71")
        lc._process_sdk_check_line("IntegrationHelper ----- Mintegral -----", "cloudx-device")
        lc._process_sdk_check_line("IntegrationHelper Adapter Version - 5.0.0", "cloudx-device")
        mintegral_standard_key = lc._normalize_sdk_network_name("Mintegral")
        _assert_equal(
            lc.sdk_check_runtime_state["cloudx-device"][mintegral_standard_key]["adapter_version"],
            "5.0.0",
            "IntegrationHelper Mintegral state was not kept separate",
        )
        _assert_equal(
            lc.sdk_check_runtime_state["cloudx-device"][mintegral_key].get("native_version"),
            "17.1.71",
            "IntegrationHelper Mintegral changed Cloudx native state",
        )

        lc._register_sdk_expected("Meta Audience Network", adapter="1.0.0")
        lc._process_sdk_check_line("IntegrationHelper ----- Meta Audience Network -----", "cloudx-device")
        lc._process_sdk_check_line("IntegrationHelper Adapter Version - 1.0.0", "cloudx-device")
        _assert_equal(
            lc.sdk_check_runtime_state["cloudx-device"]["metaaudiencenetwork"]["adapter_version"],
            "1.0.0",
            "IntegrationHelper state was not kept separate",
        )
        _assert_equal(
            lc.sdk_check_runtime_state["cloudx-device"]["metaaudiencenetworkcloudx"]["adapter_version"],
            "4.0.0",
            "Cloudx state was overwritten by IntegrationHelper",
        )

        _assert_equal(
            lc._match_sdk_expected_key("Liftoff Monetization"),
            "",
            "IntegrationHelper matcher must not fall through to Cloudx-only entries",
        )
        lc._register_sdk_expected("Liftoff Monetization (vungle)", adapter="12.0.0")
        liftoff_key = lc._normalize_sdk_network_name("Liftoff Monetization (vungle)")
        _assert_equal(
            lc._match_sdk_expected_key("Liftoff Monetization"),
            liftoff_key,
            "Liftoff Monetization alias did not match the list label",
        )
        _assert_equal(
            lc._match_sdk_expected_key("Liftoff Monetize"),
            liftoff_key,
            "Liftoff Monetize alias did not match the list label",
        )
        lc._process_sdk_check_line("IntegrationHelper ----- Liftoff Monetize -----", "cloudx-device")
        lc._process_sdk_check_line("IntegrationHelper Adapter Version - 12.0.0", "cloudx-device")
        _assert_equal(
            lc.sdk_check_runtime_state["cloudx-device"][liftoff_key]["adapter_version"],
            "12.0.0",
            "IntegrationHelper Liftoff alias did not update the standard entry",
        )
        _assert_equal(
            lc.sdk_check_runtime_state["cloudx-device"]["liftoffmonetizationvunglecloudx"].get("adapter_version"),
            "3.0.0",
            "IntegrationHelper Liftoff alias overwrote Cloudx state",
        )
    finally:
        lc.active_platform = original_platform
        lc.connected_devices_info = original_devices
        lc.sdk_check_active = original_sdk_active
        lc.sdk_check_search_list[:] = original_search_list
        lc.sdk_check_expected_map = {}
        lc.sdk_check_expected_order = []
        lc.sdk_check_runtime_state = {}
        lc.sdk_check_current_network = {}


def test_max_sdk_logs() -> None:
    original_platform = lc.active_platform
    original_devices = lc.connected_devices_info
    original_sdk_active = lc.sdk_check_active
    original_search_list = list(lc.sdk_check_search_list)
    original_expected_map = lc.sdk_check_expected_map
    original_expected_order = lc.sdk_check_expected_order
    original_runtime_state = lc.sdk_check_runtime_state
    original_current_network = lc.sdk_check_current_network
    original_emit = lc.socketio.emit
    try:
        lc.active_platform = "android"
        lc.connected_devices_info = []
        lc.sdk_check_active = True
        lc.sdk_check_search_list = []
        lc.sdk_check_expected_map = {}
        lc.sdk_check_expected_order = []
        lc.sdk_check_runtime_state = {}
        lc.sdk_check_current_network = {}

        presets = lc._load_sdk_check_presets()
        c193_lines = presets[_current_android_sdk_preset_key(presets)]["lines"]
        max_expected = {}
        for line in c193_lines:
            if " - MAX" not in line:
                continue
            parsed = lc._parse_sdk_expected_line(line)
            _assert(parsed is not None, f"MAX entry cannot be parsed: {line}")
            _assert_equal(parsed.get("source"), "max", f"MAX entry source missing: {line}")
            max_expected[parsed["network"]] = parsed

        original_emit = lc.socketio.emit
        lc.socketio.emit = lambda *_args, **_kwargs: None
        try:
            lc.sdk_check({"text": "\n".join(c193_lines)})
        finally:
            lc.socketio.emit = original_emit

        core_key = lc._normalize_sdk_network_name("MAX / AppLovin - MAX")
        failed_core_line = (
            "09-03 14:38:39.685 com.indiez.nonogram 7428 8001 D AppLovinSdk "
            "[TaskInitializeSdk] AppLovin SDK 99.9.9 initialization failed"
        )
        _assert(not lc._process_sdk_max_line(failed_core_line, "max-device"), "failed MAX core init must be ignored")
        _assert(core_key not in lc.sdk_check_runtime_state.get("max-device", {}), "failed MAX core init created state")

        original_emit = lc.socketio.emit
        lc.socketio.emit = lambda *_args, **_kwargs: None
        try:
            core_line = (
                "09-03 14:38:39.685\tcom.indiez.nonogram\t7428\t8001\tD\tAppLovinSdk\t"
                "[TaskInitializeSdk] AppLovin SDK 13.6.4 initialization succeeded in 94ms"
            )
            lc._process_sdk_check_line(core_line, "max-device")
        finally:
            lc.socketio.emit = original_emit

        core_state = lc.sdk_check_runtime_state["max-device"][core_key]
        _assert_equal(core_state.get("sdk_version"), "13.6.4", "MAX core SDK version was not parsed")
        _assert_equal(core_state.get("adapter_version"), "", "MAX core line must update only one SDK version")

        started_core_line = core_line.replace("initialization succeeded", "initialization started").replace("13.6.4", "99.9.9")
        _assert(not lc._process_sdk_max_line(started_core_line, "max-device"), "MAX core parser accepted a non-succeeded line")
        _assert_equal(core_state.get("sdk_version"), "13.6.4", "non-succeeded MAX core line overwrote the version")

        facebook_line = (
            "09-03 13:58:14.758\tcom.indiez.nonogram\t24597\t25054\tD\tAppLovinSdk\t"
            "[HealthEventsReporter] Reporting signal_collection_success with extra parameters "
            "collection [{duration_ms=0, ad_format=REWARDED, ad_unit_id=08072f2e4324b79d, "
            "adapter_version=6.22.0.0, network_name=FACEBOOK_NETWORK, "
            "adapter_class=com.applovin.mediation.adapters.FacebookMediationAdapter}]"
        )
        original_emit = lc.socketio.emit
        lc.socketio.emit = lambda *_args, **_kwargs: None
        try:
            lc._process_sdk_check_line(facebook_line, "max-device")
        finally:
            lc.socketio.emit = original_emit

        facebook_key = lc._normalize_sdk_network_name("Meta Audience Network - MAX")
        facebook_state = lc.sdk_check_runtime_state["max-device"][facebook_key]
        _assert_equal(facebook_state.get("adapter_version"), "6.22.0.0", "FACEBOOK_NETWORK adapter version was not parsed")
        _assert_equal(facebook_state.get("observed_network_name"), "FACEBOOK_NETWORK", "MAX network name was not retained")
        _assert_equal(
            lc._sdk_result_status(facebook_state.get("adapter_version"), max_expected["Meta Audience Network - MAX"]["adapter"]),
            "PASSED",
            "FACEBOOK_NETWORK adapter version did not compare against the preset",
        )

        alias_cases = [
            ("IRONSOURCE_NETWORK", "LevelPlay / ironSource - MAX"),
            ("BIDMACHINE_NETWORK", "BidMachine - MAX"),
            ("BIGO_NETWORK", "Bigo Ads - MAX"),
            ("CHARTBOOST_NETWORK", "Chartboost - MAX"),
            ("DT_EXCHANGE", "Digital Turbine (fyber) - MAX"),
            ("GOOGLE_AD_MANAGER_NETWORK", "Google (AdMob and Ad Manager) - MAX"),
            ("INMOBI_NETWORK", "InMobi - MAX"),
            ("LINE_NETWORK", "LINE Ads - MAX"),
            ("LIFTOFF_NETWORK", "Liftoff Monetization (vungle) - MAX"),
            ("MINTEGRAL_NETWORK", "Mintegral - MAX"),
            ("MOBILEFUSE_NETWORK", "Mobilefuse - MAX"),
            ("MOLOCO_NETWORK", "Moloco - MAX"),
            ("OGURY_NETWORK", "Ogury - MAX"),
            ("PANGLE_NETWORK", "Pangle (Tiktok) - MAX"),
            ("PUBMATIC_NETWORK", "PubMatic (OpenWrap) - MAX"),
            ("UNITY_ADS_NETWORK", "UnityAds - MAX"),
            ("VERVE_NETWORK", "Verve / Pubnative - MAX"),
            ("YANDEX_NETWORK", "Yandex - MAX"),
            ("YSO_NETWORK", "YSO - MAX"),
            ("ASCENDX_NETWORK", "Ascendx - MAX"),
            ("MATICOO_NETWORK", "Yeahmobi/ Maticoo - MAX"),
            ("TAURUSX_NETWORK", "TaurusX - MAX"),
            ("PRADO_NETWORK", "Prado - MAX"),
            ("BIGO_BIDDING", "Bigo Ads - MAX"),
            ("BIGO_NATIVE_BIDDING", "Bigo Ads - MAX"),
            ("CHARTBOOST_BIDDING", "Chartboost - MAX"),
            ("BIDMACHINE_BIDDING", "BidMachine - MAX"),
            ("FYBER_BIDDING", "Digital Turbine (fyber) - MAX"),
            ("INMOBI_NATIVE_BIDDING", "InMobi - MAX"),
            ("MINTEGRAL_NATIVE_BIDDING", "Mintegral - MAX"),
            ("TIKTOK_NATIVE_BIDDING", "Pangle (Tiktok) - MAX"),
            ("OGURY_PRESAGE_BIDDING", "Ogury - MAX"),
            ("VUNGLE_NATIVE_BIDDING", "Liftoff Monetization (vungle) - MAX"),
            ("MOLOCO_NATIVE_BIDDING", "Moloco - MAX"),
        ]
        for observed_name, display_name in alias_cases:
            expected = max_expected.get(display_name)
            if not expected:
                continue
            version = expected["adapter"]
            _assert(version, f"MAX adapter preset is empty: {display_name}")
            if not re.search(r"\d", version):
                # e.g. "Skip": the preset only checks that the adapter is present.
                continue
            metadata_line = (
                "[HealthEventsReporter] Reporting signal_collection_success with extra parameters "
                f"collection [{{adapter_version={version}, network_name={observed_name}, "
                "adapter_class=com.applovin.mediation.adapters.TestMediationAdapter}}]"
            )
            _assert(lc._process_sdk_max_line(metadata_line, "alias-device"), f"MAX metadata did not update: {display_name}")
            expected_key = lc._normalize_sdk_network_name(display_name)
            actual = lc.sdk_check_runtime_state["alias-device"][expected_key].get("adapter_version")
            _assert_equal(actual, version, f"MAX alias mapping failed for {observed_name}")
            _assert_equal(lc._sdk_result_status(actual, version), "PASSED", f"MAX version compare failed for {display_name}")
    finally:
        lc.active_platform = original_platform
        lc.connected_devices_info = original_devices
        lc.sdk_check_active = original_sdk_active
        lc.sdk_check_search_list[:] = original_search_list
        lc.sdk_check_expected_map = original_expected_map
        lc.sdk_check_expected_order = original_expected_order
        lc.sdk_check_runtime_state = original_runtime_state
        lc.sdk_check_current_network = original_current_network
        lc.socketio.emit = original_emit


def test_ios_max_sdk_search_only() -> None:
    """iOS MAX search must be isolated from the legacy iOS log reader."""
    original_platform = lc.active_platform
    original_sdk_active = lc.sdk_check_active
    original_search_list = list(lc.sdk_check_search_list)
    original_expected_map = lc.sdk_check_expected_map
    original_expected_order = lc.sdk_check_expected_order
    original_runtime_state = lc.sdk_check_runtime_state
    original_current_network = lc.sdk_check_current_network
    original_pending = dict(lc.sdk_max_ios_pending_lines)
    original_core_pending = dict(lc.sdk_max_ios_core_pending_lines)
    original_emit = lc.socketio.emit
    try:
        lc.active_platform = "ios"
        lc.sdk_check_active = False
        lc.sdk_check_search_list = []
        lc.sdk_check_expected_map = {}
        lc.sdk_check_expected_order = []
        lc.sdk_check_runtime_state = {}
        lc.sdk_check_current_network = {}
        lc.sdk_max_ios_pending_lines = {}
        lc.sdk_max_ios_core_pending_lines = {}
        lc.socketio.emit = lambda *_args, **_kwargs: None

        lc.sdk_check({
            "text": (
                "Ads Network\tAdapter\tNative\n"
                "MAX / AppLovin - MAX\t\t13.6.4\n"
                "Yandex - MAX\t8.5.0.1\t"
            )
        })

        core_line = (
            "Sep 18 17:10:58 iPhone-11-pro PixelArt(AppLovinSDK)[2014] <Notice>: "
            "[TaskInitializeSdk] AppLovin SDK 13.6.4 initialization succeeded"
        )
        lc._process_sdk_check_line(core_line, "ios-device")

        max_lines = [
            (
                "Sep 18 17:10:59 iPhone-11-pro PixelArt(AppLovinSDK)[2014] <Notice>: "
                "[AppLovinSdk] DEBUG [ALHealthEventsReporter] Reporting signal_collection_success "
                "with extra parameters {"
            ),
            '    "adapter_version" = "8.5.0.1";',
            '    "network_name" = "YANDEX_BIDDING";',
            "}",
        ]
        for line in max_lines:
            lc._process_sdk_check_line(line, "ios-device")

        core_key = lc._normalize_sdk_network_name("MAX / AppLovin - MAX")
        core_state = lc.sdk_check_runtime_state["ios-device"][core_key]
        _assert_equal(core_state.get("sdk_version"), "13.6.4", "iOS MAX core SDK version was not parsed")

        yandex_key = lc._normalize_sdk_network_name("Yandex - MAX")
        yandex_state = lc.sdk_check_runtime_state["ios-device"][yandex_key]
        _assert_equal(yandex_state.get("adapter_version"), "8.5.0.1", "iOS MAX adapter version was not parsed")
        _assert_equal(
            yandex_state.get("observed_network_name"),
            "YANDEX_BIDDING",
            "iOS MAX network name was not parsed",
        )

        core_block_lines = [
            "Sep 18 18:29:05 iPhone-11-pro PixelArt(AppLovinSDK)[2628] <Notice>: [AppLovinSdk] DEBUG [AppLovinSdk]",
            "========================================",
            "=====AppLovin SDK=====",
            "===SDK Versions===",
            "Version: 13.6.4",
        ]
        for line in core_block_lines:
            lc._process_sdk_check_line(line, "ios-core-device")
        core_block = lc.sdk_check_runtime_state["ios-core-device"][core_key]
        _assert_equal(
            core_block.get("sdk_version"),
            "13.6.4",
            "iOS MAX AppLovin SDK version block was not parsed",
        )

        source_text = (ROOT / "Log_checker.py").read_text(encoding="utf-8", errors="ignore")
        _assert(
            "process_ios_package_log_stream_chunk(device_id, raw_chunk)" in source_text,
            "iOS reader must route raw framing to Package Log",
        )
        _assert(
            "active_ios_package_log_stream_modes" in source_text
            and "for raw_line in raw_chunk.splitlines():" in source_text,
            "iOS Package Log must detect newline streams instead of assuming NUL framing",
        )
        _assert("pending_record" not in source_text, "MAX SDK change must not add a shared iOS log buffer")
    finally:
        lc.active_platform = original_platform
        lc.sdk_check_active = original_sdk_active
        lc.sdk_check_search_list[:] = original_search_list
        lc.sdk_check_expected_map = original_expected_map
        lc.sdk_check_expected_order = original_expected_order
        lc.sdk_check_runtime_state = original_runtime_state
        lc.sdk_check_current_network = original_current_network
        lc.sdk_max_ios_pending_lines = original_pending
        lc.sdk_max_ios_core_pending_lines = original_core_pending
        lc.socketio.emit = original_emit


def test_audiomob_open_measurement_sdk_log() -> None:
    """AudioMob Android logs expose the SDK version inside Open Measurement text."""
    original_platform = lc.active_platform
    original_devices = lc.connected_devices_info
    original_sdk_active = lc.sdk_check_active
    original_search_list = list(lc.sdk_check_search_list)
    original_expected_map = lc.sdk_check_expected_map
    original_expected_order = lc.sdk_check_expected_order
    original_runtime_state = lc.sdk_check_runtime_state
    original_current_network = lc.sdk_check_current_network
    original_emit = lc.socketio.emit
    try:
        lc.active_platform = "android"
        lc.connected_devices_info = [{"id": "audio-device", "name": "AudioMob device"}]
        lc.sdk_check_active = True
        lc.sdk_check_search_list = []
        lc.sdk_check_expected_map = {}
        lc.sdk_check_expected_order = []
        lc.sdk_check_runtime_state = {}
        lc.sdk_check_current_network = {}
        emitted = []
        lc.socketio.emit = lambda event, payload=None, **_kwargs: emitted.append((event, payload))

        parsed = lc._parse_sdk_expected_line("AudioMob\t10.2.3")
        _assert(parsed is not None, "AudioMob preset row cannot be parsed")
        lc._register_sdk_expected(
            parsed["network"],
            adapter=parsed["adapter"],
            sdk=parsed["sdk"],
            log_search=parsed["log_search"],
        )

        log_line = (
            "09-28 10:36:05.716\tcom.indiez.nonogram\t3646\t-\tI\tAudiomob\t"
            "Open Measurement started (SDK: 10.2.3)."
        )
        lc._process_sdk_check_line(log_line, "audio-device")

        key = lc._normalize_sdk_network_name("AudioMob")
        state = lc.sdk_check_runtime_state["audio-device"][key]
        _assert_equal(state.get("adapter_version"), "10.2.3", "AudioMob Open Measurement SDK version was not captured")
        _assert_equal(
            lc._sdk_result_status(state.get("adapter_version"), parsed["adapter"]),
            "PASSED",
            "AudioMob Open Measurement SDK version did not compare against the preset",
        )
        rows = next(payload for event, payload in reversed(emitted) if event == "update_sdk_check_table")
        _assert(
            any(row.get("status") == "PASSED" and "10.2.3" in row.get("display_text", "") for row in rows),
            "AudioMob SDK check did not emit a PASSED result",
        )
    finally:
        lc.active_platform = original_platform
        lc.connected_devices_info = original_devices
        lc.sdk_check_active = original_sdk_active
        lc.sdk_check_search_list[:] = original_search_list
        lc.sdk_check_expected_map = original_expected_map
        lc.sdk_check_expected_order = original_expected_order
        lc.sdk_check_runtime_state = original_runtime_state
        lc.sdk_check_current_network = original_current_network
        lc.socketio.emit = original_emit


def test_sdk_preset_switch_does_not_race_stop_start() -> None:
    """Changing presets must replace the running check with one atomic start."""
    source = (ROOT / "Log_checker.py").read_text(encoding="utf-8", errors="ignore")
    apply_block = source.split("function applySdkCheckPreset(name) {", 1)[1].split(
        "renderSdkCheckPresetOptions();", 1
    )[0]
    _assert(
        "socket.emit('start_sdk_check', {text: input.value});" in apply_block,
        "preset selection must start the newly selected SDK check",
    )
    _assert(
        "socket.emit('stop_sdk_check');" not in apply_block,
        "preset selection must not race a stop event against the replacement start",
    )


def test_clear_all_resets_sdk_check_state() -> None:
    """Clear All must leave SDK Check ready for a fresh preset selection."""
    original_active = lc.sdk_check_active
    original_search_list = lc.sdk_check_search_list
    original_input_list = lc.sdk_check_input_list
    original_expected_map = lc.sdk_check_expected_map
    original_runtime_state = lc.sdk_check_runtime_state
    original_current_network = lc.sdk_check_current_network
    original_expected_order = lc.sdk_check_expected_order
    original_ios_pending = lc.sdk_max_ios_pending_lines
    original_ios_core_pending = lc.sdk_max_ios_core_pending_lines
    original_emit = lc.socketio.emit
    try:
        lc.sdk_check_active = True
        lc.sdk_check_search_list = [{"network": "Old SDK"}]
        lc.sdk_check_input_list = [{"type": "label", "display_name": "Old SDK"}]
        lc.sdk_check_expected_map = {"oldsdk": {"display_name": "Old SDK"}}
        lc.sdk_check_runtime_state = {"device": {"oldsdk": {"adapter_version": "1.0.0"}}}
        lc.sdk_check_current_network = {"device": "Old SDK"}
        lc.sdk_check_expected_order = ["oldsdk"]
        lc.sdk_max_ios_pending_lines = {"device": "pending"}
        lc.sdk_max_ios_core_pending_lines = {"device": "pending"}
        lc.socketio.emit = lambda *_args, **_kwargs: None

        lc.cl()

        _assert(not lc.sdk_check_active, "Clear All must stop the old SDK Check session")
        _assert(not lc.sdk_check_search_list, "Clear All left the old SDK search list")
        _assert(not lc.sdk_check_input_list, "Clear All left the old SDK input list")
        _assert(not lc.sdk_check_expected_map, "Clear All left the old SDK preset map")
        _assert(not lc.sdk_check_runtime_state, "Clear All left old SDK runtime results")
        _assert(not lc.sdk_check_current_network, "Clear All left the old SDK current network")
        _assert(not lc.sdk_check_expected_order, "Clear All left the old SDK preset order")
        _assert(not lc.sdk_max_ios_pending_lines, "Clear All left pending iOS MAX SDK data")
        _assert(not lc.sdk_max_ios_core_pending_lines, "Clear All left pending iOS MAX core data")
    finally:
        lc.sdk_check_active = original_active
        lc.sdk_check_search_list = original_search_list
        lc.sdk_check_input_list = original_input_list
        lc.sdk_check_expected_map = original_expected_map
        lc.sdk_check_runtime_state = original_runtime_state
        lc.sdk_check_current_network = original_current_network
        lc.sdk_check_expected_order = original_expected_order
        lc.sdk_max_ios_pending_lines = original_ios_pending
        lc.sdk_max_ios_core_pending_lines = original_ios_core_pending
        lc.socketio.emit = original_emit


def test_platform_reconnect_contract() -> None:
    """A server restart must restore the persisted platform on Socket.IO reconnect."""
    rendered = lc.app.test_client().get("/").get_data(as_text=True)
    _assert("socket.on('connect'" in rendered, "platform reconnect handler is missing")
    _assert("reset: false" in rendered, "platform reconnect must not clear runtime state")
    _assert("socket.emit('set_platform'" in rendered, "platform reconnect does not resync the backend")


def test_platform_bootstrap_sdk_state_contract() -> None:
    """Initial platform bootstrap must not hit the SDK Check temporal dead zone."""
    source = (ROOT / "Log_checker.py").read_text(encoding="utf-8", errors="ignore")
    running_declaration = source.find("let sdkCheckRunning = false;")
    reset_function = source.find("function resetSdkCheckUiState(clearInput = false)")
    _assert(running_declaration >= 0, "SDK Check running state declaration is missing")
    _assert(
        running_declaration < reset_function,
        "SDK Check running state must be declared before platform bootstrap calls resetSdkCheckUiState",
    )
    reset_block = source[reset_function:source.find("function resetRuntimeUiForPlatformSwitch", reset_function)]
    _assert(
        "typeof sdkCheckRunning" not in reset_block,
        "SDK Check reset must not use a temporal-dead-zone typeof guard",
    )
    bootstrap_block = source[source.find("platformBtn?.addEventListener('click', showPlatformModal);"):source.find("// --- Tab Logic ---")]
    _assert(
        "window.setTimeout(() =>" in bootstrap_block,
        "platform bootstrap must wait until all UI state declarations are initialized",
    )


def test_device_filter_reset_contract() -> None:
    """A stale device selection must not hide logs after a clear/platform switch."""
    source = (ROOT / "Log_checker.py").read_text(encoding="utf-8", errors="ignore")
    _assert("function resetSelectedDeviceFilter()" in source, "device filter reset helper is missing")
    _assert(
        "resetSelectedDeviceFilter();\n            syncPlatformUi();" in source,
        "runtime reset must return the device filter to All Devices",
    )
    _assert(
        "resetRuntimeUiForPlatformSwitch();\n            socket.emit('set_platform'" in source,
        "platform switching must clear the stale device selection before resync",
    )
    _assert(
        "else {\n                resetSelectedDeviceFilter();\n            }" in source,
        "device discovery must reset a selection whose device disappeared",
    )


def test_platform_switch_drops_stale_device_status_contract() -> None:
    """A late discovery result from the old platform must be ignored."""
    source = (ROOT / "Log_checker.py").read_text(encoding="utf-8", errors="ignore")
    _assert("platform_generation = 0" in source, "platform generation state is missing")
    _assert(
        "generation != platform_generation or active_platform != platform" in source,
        "device manager must invalidate an old discovery cycle",
    )
    _assert('"platform": platform' in source, "device status payload must identify its platform")
    _assert(
        "if (!statusPlatform || statusPlatform !== activePlatform) return;" in source,
        "frontend must reject untagged or stale device status from another platform",
    )
    set_platform_block = source.split("@socketio.on('set_platform')", 1)[1].split(
        "@socketio.on('toggle_record')", 1
    )[0]
    _assert("platform_changed" in set_platform_block, "backend platform transition must detect a stale platform")
    _assert(
        "or platform_changed" in set_platform_block,
        "backend platform transition must reset stale device state even when reset=false",
    )


def test_ios_reader_singleton_contract() -> None:
    source = (ROOT / "Log_checker.py").read_text(encoding="utf-8", errors="ignore")
    for marker in (
        "reader_thread = threading.current_thread()",
        "current_reader = active_ios_log_readers.get(device_id)",
        "if thread and thread.is_alive():",
        "thread.join(timeout=2)",
        "readers_to_stop = []",
        "for did, reason in readers_to_stop:",
    ):
        _assert(marker in source, f"iOS reader singleton guard is missing: {marker}")
    _assert(
        "active_ios_log_readers.get(device_id) is thread" in source,
        "iOS reader shutdown must not remove a replacement reader",
    )


def test_clear_app_data() -> None:
    """Package Logcat "Clear data": Android pm clear; iOS empties a Development build's container."""
    apps = {
        "com.indiez.nonogram": {"CFBundleExecutable": "PixelArt", "CFBundleDisplayName": "Pixel Art",
                                "Entitlements": {"get-task-allow": True}},
        "com.indiez.tf": {"CFBundleExecutable": "TfGame", "Entitlements": {"get-task-allow": False}},
    }
    calls, adb_calls = [], []

    def fake_pmd3(args, timeout):
        calls.append(list(args))
        if args[:2] == ["apps", "list"]:
            return types.SimpleNamespace(stdout=json.dumps(apps), stderr="", returncode=0)
        if args[:3] == ["developer", "dvt", "proclist"]:
            return types.SimpleNamespace(stdout=json.dumps([{"pid": 3938, "name": "PixelArt"}, {"pid": 1, "name": "launchd"}]), stderr="", returncode=0)
        return types.SimpleNamespace(stdout="", stderr="", returncode=0)

    def fake_run(command, **kwargs):
        if command[:2] == ["/fake/python", "-c"]:
            calls.append(["helper", command[3], command[4]])
            return types.SimpleNamespace(stdout='noise\n{"removed": 25, "left": []}\n', stderr="Event loop is closed", returncode=0)
        if command[0] == lc.ADB_EXECUTABLE:
            adb_calls.append(list(command))
            return types.SimpleNamespace(stdout="Success\n", stderr="", returncode=0)
        raise AssertionError(f"unexpected command {command}")

    original = (lc._pymobiledevice3_run, lc._perf_ios_python, lc.subprocess.run, list(lc.connected_devices_info), lc.active_platform)
    try:
        lc._pymobiledevice3_run = fake_pmd3
        lc._perf_ios_python = lambda: "/fake/python"
        lc.subprocess.run = fake_run
        client = lc.app.test_client()

        lc.active_platform = "ios"
        lc.connected_devices_info[:] = [{"id": "00008110-00067D613C7B801E", "platform": "ios"}]
        ok = client.post("/api/clear-app-data", json={"search": "PixelArt"}).get_json()
        _assert(ok["ok"] and ok["removed"] == 25 and ok["stopped"] and ok["bundle_id"] == "com.indiez.nonogram", f"iOS clear failed: {ok}")
        _assert(["developer", "dvt", "kill", "--udid", "00008110-00067D613C7B801E", "--userspace", "3938"] in calls,
                "the running game must be stopped before its data is cleared")
        _assert(calls.index(["helper", "00008110-00067D613C7B801E", "com.indiez.nonogram"]) > calls.index(
            ["developer", "dvt", "kill", "--udid", "00008110-00067D613C7B801E", "--userspace", "3938"]), "stop first, then clear")
        _assert_equal(ok["stopped"], "stopped", "the stop result must be reported")
        # iOS below 17.4 without a Developer Disk Image: no proclist, so never clear under a running game.
        proclist_ok = {"value": False}
        original_fake = lc._pymobiledevice3_run

        def fake_old_ios(args, timeout):
            if args[:3] == ["developer", "dvt", "proclist"]:
                calls.append(list(args))
                return types.SimpleNamespace(stdout="No-root userspace tunnel unavailable", stderr="", returncode=1)
            return original_fake(args, timeout)

        lc._pymobiledevice3_run = fake_old_ios
        calls.clear()
        held = client.post("/api/clear-app-data", json={"search": "PixelArt"})
        _assert_equal((held.status_code, held.get_json()["error"]), (400, "stop_unavailable"), "an unstoppable game must not be cleared")
        _assert(not any(c[0] == "helper" for c in calls), "nothing may be cleared before the user closes the game")
        _assert(["developer", "dvt", "proclist", "--udid", "00008110-00067D613C7B801E"] in calls,
                "without the userspace tunnel the direct developer service must be tried too")
        confirmed = client.post("/api/clear-app-data", json={"search": "PixelArt", "assume_stopped": True}).get_json()
        _assert(confirmed["ok"] and confirmed["stopped"] == "unavailable", f"clear after the user closed the game failed: {confirmed}")
        _assert("return send(true);" in client.get("/").get_data(as_text=True), "the UI must ask the user to close the game, then clear")
        lc._pymobiledevice3_run = original_fake
        calls.clear()
        refused = client.post("/api/clear-app-data", json={"search": "TfGame"})
        _assert_equal((refused.status_code, refused.get_json()["error"]), (400, "not_development_build"), "TestFlight builds cannot be cleared")
        _assert(not any(c[0] == "helper" for c in calls), "a refused app must not be touched")
        _assert('for top in TOP:' in lc.IOS_CLEAR_DATA_HELPER_SOURCE and '("Documents", "Library", "tmp")' in lc.IOS_CLEAR_DATA_HELPER_SOURCE,
                "iOS clear must empty Documents, Library and tmp")

        lc.active_platform = "android"
        lc.connected_devices_info[:] = [{"id": "R5CR1282PAK", "platform": "android"}]
        ok = client.post("/api/clear-app-data", json={"search": "com.indiez.nonogram"}).get_json()
        _assert(ok["ok"] and ok["platform"] == "android", f"Android clear failed: {ok}")
        _assert_equal(adb_calls[-1], [lc.ADB_EXECUTABLE, "-s", "R5CR1282PAK", "shell", "pm", "clear", "com.indiez.nonogram"],
                      "Android must use pm clear")
        bad = client.post("/api/clear-app-data", json={"search": "com.x; rm -rf /"})
        _assert_equal(bad.get_json()["error"], "invalid_package", "a non-package value must be refused")
        lc.connected_devices_info[:] = []
        _assert_equal(client.post("/api/clear-app-data", json={"search": "com.indiez.nonogram"}).get_json()["error"],
                      "no_device", "no device must be reported")

        html = client.get("/").get_data(as_text=True)
        _assert('id="clearAppDataBtn"' in html and ">Clear data</button>" in html, "Clear data button is missing")
        _assert(html.index('id="startPackageLogBtn"') < html.index('id="clearAppDataBtn"') < html.index('id="openPackageHistoryBtn"'),
                "Clear data must sit with the Start buttons")
        _assert("if (!confirm(" in html and "fetch('/api/clear-app-data'" in html, "Clear data must ask before deleting")
        _assert("'\\n(iOS: game" in html, "JS string must keep \\n escaped")
    finally:
        lc._pymobiledevice3_run, lc._perf_ios_python, lc.subprocess.run = original[0], original[1], original[2]
        lc.connected_devices_info[:] = original[3]
        lc.active_platform = original[4]


def test_ios_os_trace_reader() -> None:
    """iOS logs: os_trace (like macOS Console) adds the app's Info/Debug lines; a switch turns it off."""
    import contextlib, datetime, io, tempfile
    calls = []
    original = (lc._ui_settings_path, lc._perf_ios_python, lc._resolve_ios_tool, lc._restart_ios_log_readers,
                set(lc.ios_os_trace_failed_devices))
    with tempfile.TemporaryDirectory() as tmp:
        try:
            lc._ui_settings_path = lambda: os.path.join(tmp, "ui_settings.json")
            lc._perf_ios_python = lambda: "/venv/bin/python"
            lc._resolve_ios_tool = lambda name: f"/bin/{name}" if name == "tidevice" else None
            lc._restart_ios_log_readers = lambda: calls.append("restart")
            lc.ios_os_trace_failed_devices.clear()
            _assert(lc._load_ui_settings()["ios_os_trace"] is False, "os_trace must be off by default")
            plain = lc._resolve_ios_syslog_command("udid-1")
            _assert((plain[0], plain[1], plain[2], plain[4]) == ("/venv/bin/python", "-u", "-c", "udid-1")
                    and lc.IOS_USB_RELAY_BRIDGE_MARKER in plain[3], "off by default must read plain syslog over USB")
            lc.ios_usb_relay_failed_devices.add("udid-1")
            _assert_equal(lc._resolve_ios_syslog_command("udid-1"), ["/bin/tidevice", "-u", "udid-1", "syslog"],
                          "a phone the USB bridge cannot read must fall back to tidevice")
            lc.ios_usb_relay_failed_devices.clear()
            client = lc.app.test_client()
            _assert('id="iosOsTraceBtn" type="button" data-on="false"' in client.get("/").get_data(as_text=True),
                    "the button must show OFF by default")
            on = client.post("/api/ui-settings", json={"ios_os_trace": True}).get_json()
            _assert(on["ok"] and on["ios_os_trace"] is True, f"switch on failed: {on}")
            _assert_equal(calls, ["restart"], "switching the mode on must restart the iOS readers")
            calls.clear()
            _assert('id="iosOsTraceBtn" type="button" data-on="true"' in client.get("/").get_data(as_text=True),
                    "the button must show ON")
            cmd = lc._resolve_ios_syslog_command("udid-1")
            _assert_equal((cmd[0], cmd[1], cmd[2], cmd[4]), ("/venv/bin/python", "-u", "-c", "udid-1"), "os_trace bridge command")
            _assert(lc.IOS_OS_TRACE_BRIDGE_MARKER in cmd[3], "the bridge must carry its marker")
            lc._perf_ios_python = lambda: ""
            _assert_equal(lc._resolve_ios_syslog_command("udid-1"), ["/bin/tidevice", "-u", "udid-1", "syslog"],
                          "without pymobiledevice3 the reader must use tidevice")
            lc._perf_ios_python = lambda: "/venv/bin/python"
            lc.ios_os_trace_failed_devices.add("udid-1")
            _assert(lc.IOS_USB_RELAY_BRIDGE_MARKER in lc._resolve_ios_syslog_command("udid-1")[3], "a failed os_trace device must fall back")
            lc.ios_os_trace_failed_devices.clear()

            off = client.post("/api/ui-settings", json={"ios_os_trace": False}).get_json()
            _assert(off["ok"] and off["ios_os_trace"] is False, f"switch off failed: {off}")
            _assert_equal(calls, ["restart"], "switching the mode must restart the iOS readers")
            _assert(lc.IOS_USB_RELAY_BRIDGE_MARKER in lc._resolve_ios_syslog_command("udid-1")[3], "off must read plain syslog")
            client.post("/api/ui-settings", json={"ios_os_trace": False})
            _assert_equal(calls, ["restart"], "an unchanged mode must not restart the readers")
            _assert_equal(client.post("/api/ui-settings", json={"ios_os_trace": "yes"}).status_code, 400, "non-bool must be refused")
            sent = []
            original_emit = lc.socketio.emit
            try:
                lc.socketio.emit = lambda event, data=None, **kw: sent.append((event, data))
                client.post("/api/ui-settings", json={"ios_os_trace": True})
                client.post("/api/ui-settings", json={"zoom": 1.0})
            finally:
                lc.socketio.emit = original_emit
            _assert_equal([e for e in sent if e[0] == "ios_os_trace_mode"], [("ios_os_trace_mode", {"on": True})],
                          "a mode change must reach every open window (and only a mode change)")
            client.post("/api/ui-settings", json={"ios_os_trace": False})
            calls.clear()
            _assert('id="iosOsTraceBtn" type="button" data-on="false"' in client.get("/").get_data(as_text=True),
                    "the button must show the saved OFF state")
        finally:
            (lc._ui_settings_path, lc._perf_ios_python, lc._resolve_ios_tool, lc._restart_ios_log_readers) = original[:4]
            lc.ios_os_trace_failed_devices.clear()
            lc.ios_os_trace_failed_devices.update(original[4])

    # Run the bridge against a fake device: Default+ lines always, Info/Debug only from the app bundle.
    ts = datetime.datetime(2026, 11, 30, 15, 58, 9)
    app_img = "/private/var/containers/Bundle/Application/X/PixelArt.app/Frameworks/UnityFramework.framework/UnityFramework"
    entries = [
        types.SimpleNamespace(pid=48297, timestamp=ts, level=1, image_name=app_img,
                              filename="/private/var/containers/Bundle/Application/X/PixelArt.app/PixelArt",
                              message="AMAEventLogger: Client event is received: level_start"),
        types.SimpleNamespace(pid=48297, timestamp=ts, level=2, image_name="/usr/lib/libxpc.dylib",
                              filename="/private/var/containers/Bundle/Application/X/PixelArt.app/PixelArt", message="xpc noise"),
        types.SimpleNamespace(pid=77, timestamp=ts, level=0, image_name="/usr/libexec/maild",
                              filename="/usr/libexec/maild", message="system notice"),
        types.SimpleNamespace(pid=48297, timestamp=ts, level=0x10, image_name="/usr/lib/libxpc.dylib",
                              filename="/private/var/containers/Bundle/Application/X/PixelArt.app/PixelArt", message="an error"),
    ]

    class FakeLockdown:
        all_values = {"DeviceName": "Galaxy iphone"}

    async def fake_usbmux(serial=None, connection_type=None):
        _assert_equal(connection_type, "USB", "a phone paired over Wi-Fi must never be used")
        _assert_equal(serial, "udid-9", "the bridge must open the given device")
        return FakeLockdown()

    class FakeOsTrace:
        def __init__(self, lockdown):
            pass

        async def syslog(self):
            for entry in entries:
                yield entry

    fake_modules = {
        "pymobiledevice3": types.ModuleType("pymobiledevice3"),
        "pymobiledevice3.lockdown": types.SimpleNamespace(create_using_usbmux=fake_usbmux),
        "pymobiledevice3.services": types.ModuleType("pymobiledevice3.services"),
        "pymobiledevice3.services.os_trace": types.SimpleNamespace(OsTraceService=FakeOsTrace),
    }
    saved_modules = {name: sys.modules.get(name) for name in fake_modules}
    saved_argv = sys.argv
    buffer = io.StringIO()
    try:
        sys.modules.update(fake_modules)
        sys.argv = ["-c", "udid-9"]
        with contextlib.redirect_stdout(buffer):
            exec(compile(lc.IOS_OS_TRACE_BRIDGE_SOURCE, "bridge", "exec"), {"__name__": "__main__"})
    finally:
        sys.argv = saved_argv
        for name, module in saved_modules.items():
            if module is None:
                sys.modules.pop(name, None)
            else:
                sys.modules[name] = module
    _assert_equal(buffer.getvalue().splitlines(), [
        "Nov 30 15:58:09 Galaxy-iphone PixelArt(UnityFramework)[48297] <Info>: AMAEventLogger: Client event is received: level_start",
        "Nov 30 15:58:09 Galaxy-iphone maild[77] <Notice>: system notice",
        "Nov 30 15:58:09 Galaxy-iphone PixelArt(libxpc.dylib)[48297] <Error>: an error",
    ], "bridge output must keep Default+ lines and the app's Info lines in tidevice format")


def test_device_names_popup() -> None:
    """Devices popup: add, rename and remove go to the shared list, never only to this computer."""
    cache = lc._shared_device_names_cache
    saved = (lc._user_data_dir, lc.connected_devices_info, lc.active_platform, lc.socketio.emit,
             lc.requests.get, lc.requests.post, lc.SHARED_DEVICE_NAMES_SCRIPT_URL)
    saved_cache = dict(cache)
    sent, posted = [], []
    phone, known = "00008101-001405582801401E", "R94Y40MZJ5T"
    sheet = {"ok": True, "devices": [{"id": known, "name": "SS A16", "platform": "android"}]}
    start = json.loads(json.dumps(sheet))

    class Reply:
        def __init__(self, body): self.body = json.loads(json.dumps(body))
        def raise_for_status(self): pass
        def json(self): return self.body

    def relay(url, json=None, timeout=None):
        posted.append((url, json))
        sheet["devices"] = [d for d in sheet["devices"] if d["id"] != json["id"]]
        if json["action"] == "set":
            sheet["devices"].append({k: json[k] for k in ("id", "name", "platform")})
        return Reply(sheet)
    with tempfile.TemporaryDirectory() as tmp:
        try:
            lc._user_data_dir = lambda: tmp
            lc.active_platform = "ios"
            lc.connected_devices_info = [{"id": phone, "name": "iOS Device", "platform": "ios"}]
            lc.socketio.emit = lambda event, data=None, **kw: sent.append((event, data))
            lc.requests.get = lambda url, **kw: Reply(sheet)
            lc.requests.post = relay
            lc.SHARED_DEVICE_NAMES_SCRIPT_URL = "https://relay.test/exec"
            cache.update(devices=None, saves=0)
            lc._custom_device_names_cache["path"] = None
            client = lc.app.test_client()

            def row(device_id):
                return next((d for d in client.get("/api/devices/names").get_json()["devices"] if d["id"] == device_id), None)

            def save(body):
                return client.post("/api/devices/names", json=body)
            client.get("/api/devices/names?refresh=1")
            _assert_equal(client.get("/api/devices/names").get_json()["devices"][0],
                          {"id": phone, "name": "", "platform": "ios", "shared": False, "connected": True},
                          "a connected phone without a name is listed first")
            added = save({"platform": "ios", "id": " 00008101001405582801401e ", "name": " iPhone  12 "})
            _assert(added.status_code == 200 and added.get_json()["id"] == phone, f"the UDID is normalized: {added.get_json()}")
            _assert_equal(posted[-1], ("https://relay.test/exec", {"action": "set", "id": phone, "name": "iPhone 12", "platform": "ios"}),
                          "a new name is written to the shared list")
            _assert_equal((row(phone)["shared"], lc.get_ios_device_name(phone)), (True, "iPhone 12"), "the shared name is used at once")
            _assert(not (Path(tmp) / lc.CUSTOM_DEVICE_NAMES_FILENAME).exists(), "nothing is saved only on this computer")
            _assert_equal((sent[-1][0], sent[-1][1]["connected_devices"][0]["name"]), ("device_status", "iPhone 12"),
                          "a connected device shows its new name at once")

            def late(url, **kw):
                cache["saves"] += 1
                return Reply(start)
            lc.requests.get = late
            lc._refresh_shared_device_names()
            _assert_equal(lc.get_ios_device_name(phone), "iPhone 12", "an answer older than a save is not used")
            for broken in (lambda url, **kw: Reply({"ok": False, "error": "server_error"}), lambda url, **kw: Reply([])):
                asked = []
                lc.requests.get = lambda url, **kw: (asked.append(url), broken(url))[1]
                _assert(not lc._refresh_shared_device_names(), "no list from the script")
                _assert_equal((asked, lc.get_ios_device_name(phone)), (["https://relay.test/exec"], "iPhone 12"),
                              "the last list stays, not the older file on Git")
            lc.requests.get = lambda url, **kw: Reply(sheet)
            save({"platform": "android", "id": known, "name": "Máy của Trúc"})
            _assert_equal(lc.get_device_name(known), "Máy của Trúc", "a shared device can be renamed")
            count = len(posted)
            for bad in ({"platform": "ios", "id": "123", "name": "x"}, {"platform": "android", "id": "a b", "name": "x"},
                        {"platform": "android", "id": "ABC123", "name": " "}, {"platform": "web", "id": "ABC123", "name": "x"},
                        {"platform": "android", "id": "ABC123", "name": "<img src=x>"}, [], None):
                _assert_equal(save(bad).status_code, 400, f"refused: {bad}")
            _assert_equal(len(posted), count, "a refused name is not sent")

            def offline(url, **kw): raise OSError("offline")

            def slow(url, **kw): raise lc.requests.exceptions.ReadTimeout()
            for broken, text in ((offline, "Chưa lưu được"), (slow, "chưa chắc đã lưu"),
                                 (lambda url, **kw: Reply({"ok": False, "error": "busy"}), "máy khác"),
                                 (lambda url, **kw: Reply([]), "Chưa lưu được")):
                lc.requests.post = broken
                failed = save({"platform": "android", "id": known, "name": "Khác"})
                _assert(failed.status_code == 502 and text in failed.get_json()["error"], f"a failed save says so: {failed.get_json()}")
                _assert_equal(lc.get_device_name(known), "Máy của Trúc", "a failed save changes nothing")
            _assert_equal(client.post("/api/devices/names/delete", json={"id": known}).status_code, 502, "a failed remove says so")
            lc.requests.post = relay
            _assert(client.post("/api/devices/names/delete", json={"id": known}).get_json()["ok"], "remove a shared device")
            _assert_equal((row(known), lc.get_device_name(known)), (None, known), "a removed device does not come back from the code")
            _assert_equal(client.post("/api/devices/names/delete", json={"id": known}).status_code, 404, "unknown device")
            lc._save_custom_device_names({known: {"name": "Cũ", "platform": "android"}, phone: {"name": "Cũ", "platform": "ios"}})
            _assert_equal((row(known)["name"], row(known)["shared"], lc.get_ios_device_name(phone)), ("Cũ", False, "iPhone 12"),
                          "a name kept by an older build stays visible, and the shared name wins")
            save({"platform": "android", "id": known, "name": "Cũ"})
            _assert_equal((row(known)["shared"], known in lc._custom_device_names()), (True, False), "sharing it clears the old copy")
            page = client.get("/").get_data(as_text=True)
            for needle in ('id="openDeviceNamesBtn"', 'id="deviceNamesModal"', 'id="deviceNamesBody"',
                           f'<a id="btnOpenSheet_DeviceNames" href="{lc.SHARED_DEVICE_NAMES_SHEET_URL}"'):
                _assert(needle in page, f"Devices popup is missing {needle}")
        finally:
            (lc._user_data_dir, lc.connected_devices_info, lc.active_platform, lc.socketio.emit,
             lc.requests.get, lc.requests.post, lc.SHARED_DEVICE_NAMES_SCRIPT_URL) = saved
            lc._custom_device_names_cache.update(path=None, devices={})
            cache.update(saved_cache)


def test_shared_device_names() -> None:
    """The file on Git is the first list when the script cannot be used, and the last list survives offline."""
    data = json.loads((ROOT / "shared_device_names.json").read_text(encoding="utf-8"))
    shared = lc._sanitize_shared_device_names(data)
    _assert_equal(len(shared), len(data["devices"]), "every shared device must be valid and listed once")
    saved = (lc._user_data_dir, lc.requests.get, lc._shared_device_names_cache["devices"], lc.connected_devices_info,
             lc.SHARED_DEVICE_NAMES_SCRIPT_URL)
    phone = "00008101-001405582801401E"

    class Reply:
        def __init__(self, body): self.body = body
        def raise_for_status(self): pass
        def json(self): return self.body
    def offline(url, **kw): raise OSError("offline")
    with tempfile.TemporaryDirectory() as tmp:
        try:
            lc._user_data_dir, lc.connected_devices_info, lc.SHARED_DEVICE_NAMES_SCRIPT_URL = (lambda: tmp), [], ""
            lc._shared_device_names_cache["devices"] = {}
            lc.requests.get = lambda url, **kw: Reply({"devices": [
                {"id": phone.lower(), "name": "Team phone", "platform": "ios"}, {"id": "BAD", "name": "<b>", "platform": "android"}, 5]})
            row = next(d for d in lc.app.test_client().get("/api/devices/names?refresh=1").get_json()["devices"] if d["id"] == phone)
            _assert_equal((row["name"], row["shared"]), ("Team phone", True), "a shared name is listed")
            _assert_equal(lc.get_ios_device_name(phone), "Team phone", "a shared name is used")
            _assert("BAD" not in lc._shared_device_names(), "names with markup are refused")
            for broken in (offline, lambda url, **kw: Reply({}), lambda url, **kw: Reply([])):
                lc.requests.get = broken
                _assert(not lc._refresh_shared_device_names(), "no list from Git")
                _assert_equal(lc.get_ios_device_name(phone), "Team phone", "the last shared list stays")
            lc._shared_device_names_cache["devices"] = None
            _assert_equal(lc.get_ios_device_name(phone), "Team phone", "the kept copy is used after an offline restart")
        finally:
            (lc._user_data_dir, lc.requests.get, lc._shared_device_names_cache["devices"], lc.connected_devices_info,
             lc.SHARED_DEVICE_NAMES_SCRIPT_URL) = saved
            lc._custom_device_names_cache.update(path=None, devices={})


def test_popup_keyboard() -> None:
    """Ctrl+A stays inside the open popup, Esc closes only the top one, Log Details uses the window."""
    html = lc.app.test_client().get("/").get_data(as_text=True)
    close_map = html[html.index("const POPUP_CLOSE_BUTTONS = {"):]
    close_map = dict(re.findall(r"(\w+): '(\w+)'", close_map[:close_map.index("};")]))
    _assert_equal(sorted(close_map), ["deviceNamesModal", "jsonModal", "logDetailModal", "packageHistoryModal", "packageQuickFilterEditor",
                                      "perfSessionsModal"], "Esc must not close the running Package Log Stream screen")
    for popup, button in close_map.items():
        _assert(f'id="{popup}"' in html and f'id="{button}"' in html, f"{popup} or its close button {button} is missing")
    for needle in ("if (e.key !== 'Escape' || e.isComposing || e.repeat || e.defaultPrevented) return;",
                   "POPUP_CLOSE_BUTTONS[topmostOpenPopup()?.id]", "selectPopupText(modal);", "packageQuickFilterEditor: 'tbody',"):
        _assert(needle in html, f"popup keyboard code is missing {needle}")
    _assert('style="width: 97vw; height: 95vh;"' in html[html.index('id="logDetailModal"'):][:400], "Log Details must fill the window")


def test_usb_only_device_readers() -> None:
    """The iOS syslog bridge opens USB only and copies bytes untouched; Wi-Fi ADB devices are ignored."""
    import io
    opened = []
    chunks = [b"Dec 24 11:00:11 iPhone Game[1] <Notice>: caf\xc3", b"\xa9\n\x00", b""]

    async def fake_usbmux(serial=None, connection_type=None):
        opened.append((serial, connection_type))
        return object()

    class FakeRelay:
        def __init__(self, lockdown):
            self.service = self

        async def connect(self):
            opened.append("connect")

        async def recv_any(self, length):
            return chunks.pop(0)

    fake_modules = {
        "pymobiledevice3": types.ModuleType("pymobiledevice3"),
        "pymobiledevice3.lockdown": types.SimpleNamespace(create_using_usbmux=fake_usbmux),
        "pymobiledevice3.services": types.ModuleType("pymobiledevice3.services"),
        "pymobiledevice3.services.syslog": types.SimpleNamespace(SyslogService=FakeRelay),
    }
    saved = {name: sys.modules.get(name) for name in fake_modules}
    saved_argv, saved_stdout = sys.argv, sys.stdout
    raw = io.BytesIO()
    try:
        sys.modules.update(fake_modules)
        sys.argv = ["-c", "udid-9"]
        sys.stdout = types.SimpleNamespace(buffer=raw)
        exec(compile(lc.IOS_USB_RELAY_BRIDGE_SOURCE, "bridge", "exec"), {"__name__": "__main__"})
    finally:
        sys.argv, sys.stdout = saved_argv, saved_stdout
        for name, module in saved.items():
            if module is None:
                sys.modules.pop(name, None)
            else:
                sys.modules[name] = module
    _assert_equal(opened, [("udid-9", "USB"), "connect"], "the bridge must open the phone over USB only")
    _assert_equal(raw.getvalue().decode("utf-8"), "Dec 24 11:00:11 iPhone Game[1] <Notice>: café\n\x00",
                  "a character cut between two packets must survive, and a closed stream must end the bridge")
    for device_id, wifi in (("R58M123ABC", False), ("emulator-5554", False), ("127.0.0.1:5555", False),
                            ("192.168.1.20:5555", True), ("adb-R58M-abc._adb-tls-connect._tcp", True)):
        _assert_equal(lc._adb_id_is_wifi(device_id), wifi, f"Wi-Fi detection for {device_id}")
    source = Path(lc.__file__).read_text(encoding="utf-8")
    _assert("ids = {did for did in ids if not _adb_id_is_wifi(did)}" in source, "the ADB device list must drop Wi-Fi devices")


def test_ios_full_log_launch() -> None:
    """Package Log iOS: reopen a Development build with OS_ACTIVITY_DT_MODE so its logs are not <private>."""
    apps = {
        "com.indiez.idletycoon.horse.racing": {"CFBundleExecutable": "HorseRacing", "CFBundleDisplayName": "Horse Racing",
                                               "Entitlements": {"get-task-allow": True}},
        "com.indiez.nonogram": {"CFBundleExecutable": "PixelArt", "CFBundleDisplayName": "Pixel Art",
                                "Entitlements": {"get-task-allow": False}, "SignerIdentity": "TestFlight Beta Distribution"},
        "com.indiez.solitaire.word.card.puzzle": {"CFBundleExecutable": "WordSolitaire", "Entitlements": {"get-task-allow": True}},
    }
    calls = []
    phone = {"version": '"18.5"\n', "mount": 0, "launch": 0, "mount_output": "mount output"}

    def fake_run(args, timeout):
        calls.append(list(args))
        if args[:2] == ["apps", "list"]:
            return types.SimpleNamespace(stdout=json.dumps(apps), stderr="", returncode=0)
        if args[:2] == ["lockdown", "get"]:
            return types.SimpleNamespace(stdout=phone["version"], stderr="", returncode=0)
        if args[:2] == ["mounter", "auto-mount"]:
            return types.SimpleNamespace(stdout="", stderr=phone["mount_output"], returncode=phone["mount"])
        if phone["launch"]:
            return types.SimpleNamespace(stdout="", stderr="launch output", returncode=phone["launch"])
        return types.SimpleNamespace(stdout="Process launched with pid 3453\n", stderr="", returncode=0)

    original = (lc._pymobiledevice3_run, list(lc.connected_devices_info), lc.target_package_name)
    try:
        lc._pymobiledevice3_run = fake_run
        _assert_equal(lc._ios_find_app(apps, "horseracing")[0], "com.indiez.idletycoon.horse.racing", "executable name must find the app")
        _assert_equal(lc._ios_find_app(apps, "Pixel Art")[0], "com.indiez.nonogram", "display name must find the app")
        _assert_equal(lc._ios_find_app(apps, "com.indiez")[0], None, "an ambiguous search must not pick an app")
        _assert_equal(lc._ios_find_app(apps, "Unknown"), (None, []), "an unknown search finds nothing")

        lc.connected_devices_info[:] = [{"id": "00008120-001C0D3C0C61A01E", "platform": "ios"}]
        client = lc.app.test_client()
        ok = client.post("/api/ios/launch-full-logs", json={"search": "HorseRacing"}).get_json()
        _assert(ok["ok"] and ok["pid"] == 3453 and ok["bundle_id"] == "com.indiez.idletycoon.horse.racing", f"launch failed: {ok}")
        _assert_equal(ok["device_id"], "00008120-001C0D3C0C61A01E", "the only USB iPhone must be used")
        _assert_equal(calls[-1], ["developer", "dvt", "launch", "--udid", "00008120-001C0D3C0C61A01E", "--userspace",
                                  "--env", "OS_ACTIVITY_DT_MODE=YES", "com.indiez.idletycoon.horse.racing -FIRDebugEnabled"],
                      "the game must be launched with OS_ACTIVITY_DT_MODE and Firebase DebugView on")
        _assert(not any(c[0] == "mounter" for c in calls), "iOS 17+ launches must stay as they were")

        # Below iOS 17: no --userspace tunnel; mount the Developer Disk Image, then launch over USB.
        udid = "00008120-001C0D3C0C61A01E"
        launch_old = ["developer", "dvt", "launch", "--udid", udid, "--env", "OS_ACTIVITY_DT_MODE=YES",
                      "com.indiez.idletycoon.horse.racing -FIRDebugEnabled"]
        for version in ('"15.5"\n', '"16.7.12"\n'):
            calls.clear()
            phone["version"] = version
            old = client.post("/api/ios/launch-full-logs", json={"search": "HorseRacing"}).get_json()
            _assert(old["ok"], f"iOS {version.strip()} launch failed: {old}")
            _assert_equal(calls[-2:], [["mounter", "auto-mount", "--udid", udid], launch_old],
                          "below iOS 17 the image is mounted, then the game opens without the tunnel")
        phone["launch"] = 1
        _assert_equal(client.post("/api/ios/launch-full-logs", json={"search": "HorseRacing"}).get_json()["error"],
                      "launch_failed_old_ios", "an old iOS must not be told to turn on Developer Mode")
        phone.update({"launch": 0, "mount": 1})
        calls.clear()
        unmounted = client.post("/api/ios/launch-full-logs", json={"search": "HorseRacing"}).get_json()
        _assert_equal((unmounted["error"], unmounted["detail"]), ("ddi_failed", "mount output"), "a failed mount is reported")
        _assert(not any(c[:2] == ["developer", "dvt"] for c in calls), "nothing is launched without the image")
        # iOS 16 refuses the image while Developer Mode is off; iOS 15 has no such switch.
        phone["mount_output"] = "ERROR Developer Mode is disabled"
        for version, error in (('"16.7.12"\n', "developer_mode_off"), ('"15.5"\n', "ddi_failed")):
            phone["version"] = version
            _assert_equal(client.post("/api/ios/launch-full-logs", json={"search": "HorseRacing"}).get_json()["error"], error,
                          f"wrong reason for iOS {version.strip()}")
        phone.update({"mount": 0, "version": '"17.2.1"\n'})
        platform = lc.sys.platform
        try:
            # iOS 17.0-17.3: only macOS can open the tunnel without root.
            lc.sys.platform = "darwin"
            _assert(client.post("/api/ios/launch-full-logs", json={"search": "HorseRacing"}).get_json()["ok"], "iOS 17.2 on a Mac")
            _assert("--native" in calls[-1] and "--userspace" not in calls[-1], "iOS 17.0-17.3 must use the macOS tunnel")
            lc.sys.platform = "win32"
            calls.clear()
            _assert_equal(client.post("/api/ios/launch-full-logs", json={"search": "HorseRacing"}).get_json()["error"],
                          "ios_17_early_needs_mac", "iOS 17.0-17.3 cannot be reached from Windows")
            _assert(not any(c[:2] == ["developer", "dvt"] for c in calls), "nothing is tried when it cannot work")
        finally:
            lc.sys.platform = platform
        for version, expected in (('"17.4"\n', (17, 4)), ('"26"\n', (26, 0)), ('"15.8.3"\n', (15, 8)), ("error\n", None)):
            phone["version"] = version
            _assert_equal(lc._ios_version(udid), expected, f"version {version.strip()}")
        phone["version"] = '"17.4"\n'
        _assert_equal(lc._ios_developer_access(udid), (["--userspace"], "", ""), "17.4 is the first version with the userspace tunnel")
        phone["version"] = '"15.5"\n'
        calls.clear()
        lc._ios_stop_app(udid, "HorseRacing")
        dvt = [c for c in calls if c[:2] == ["developer", "dvt"]]
        _assert_equal(dvt, [["developer", "dvt", "proclist", "--udid", udid]], "Clear data must use plain USB below iOS 17")
        phone["mount"] = 1
        _assert_equal(lc._ios_stop_app(udid, "HorseRacing"), "unavailable", "Clear data without the image must ask the user to close the game")
        phone.update({"mount": 0, "version": ""})
        client.post("/api/ios/launch-full-logs", json={"search": "HorseRacing"})
        _assert("--userspace" in calls[-1], "an unreadable version keeps the iOS 17+ way")
        phone["version"] = '"18.5"\n'
        calls.clear()
        refused = client.post("/api/ios/launch-full-logs", json={"search": "PixelArt"})
        _assert_equal((refused.status_code, refused.get_json()["error"]), (400, "not_development_build"), "TestFlight builds must be refused")
        _assert(not any(c[:2] == ["developer", "dvt"] for c in calls), "a refused build must not be launched")
        _assert_equal(client.post("/api/ios/launch-full-logs", json={"search": "HorseRacing", "device_id": "other"}).get_json()["error"],
                      "device_not_connected", "only a connected USB iPhone may be used")
        lc.connected_devices_info[:] = [{"id": "a", "platform": "ios"}, {"id": "b", "platform": "ios"}]
        _assert_equal(client.post("/api/ios/launch-full-logs", json={"search": "HorseRacing"}).get_json()["error"],
                      "choose_device", "two iPhones need a chosen device")
        lc.connected_devices_info[:] = []
        _assert_equal(client.post("/api/ios/launch-full-logs", json={"search": "HorseRacing"}).get_json()["error"],
                      "no_ios_device", "no USB iPhone must be reported")
        html = client.get("/").get_data(as_text=True)
        for code in ("launch_failed_old_ios:", "ddi_failed:", "developer_mode_off:", "ios_17_early_needs_mac:"):
            _assert(code in html, f"the page has no message for {code}")
        _assert('id="iosFullLogLaunchBtn"' in html and "fetch('/api/ios/launch-full-logs'" in html,
                "Package Log must have the iOS full-log button")
        _assert("classList.toggle('hidden', activePlatform !== 'ios')" in html, "the full-log button is for iOS only")
        # "Start (iOS 26+)" next to Start: starts the capture, then reopens the game.
        _assert('id="startPackageLogIosFullBtn"' in html and ">Start (iOS 26+)</button>" in html, "Start (iOS 26+) button is missing")
        _assert(html.index('id="startPackageLogBtn"') < html.index('id="startPackageLogIosFullBtn"') < html.index('id="openPackageHistoryBtn"'),
                "Start (iOS 26+) must sit right after Start")
        _assert("document.getElementById('startPackageLogIosFullBtn')?.classList.toggle('hidden', activePlatform !== 'ios');" in html,
                "Start (iOS 26+) must show on iOS only")
        sync = html[html.index("function syncPlatformUi() {"):]
        _assert("document.getElementById('startPackageLogIosFullBtn')?.classList.toggle('hidden', platform !== 'ios');" in sync[:600],
                "a platform change from the server must also show/hide Start (iOS 26+)")
        _assert("if (startPackageLogFromInput()) launchIosFullLogs(document.getElementById('iosFullLogLaunchBtn'));" in html,
                "Start (iOS 26+) must start the capture before reopening the game")
    finally:
        lc._pymobiledevice3_run = original[0]
        lc.connected_devices_info[:] = original[1]
        lc.target_package_name = original[2]


def test_ios_transport_fallback_contract() -> None:
    """iOS discovery must ignore trusted network-paired tidevice rows."""
    original_resolve = lc._resolve_ios_tool
    original_run = lc.subprocess.run
    outputs = [
        """UDID                                      SerialNumber    NAME        MarketName             ProductVersion    ConnType
00008030-0009398422F3C02E  V149104TF2      iPad gen 9   iPad (9th generation)  18.5  ConnectionType.NETWORK
eb6b13cc453f5a53ef07ff7149858a8635d18c10  F17VXQA8JCLH    iPhone X     iPhone X               16.7.12  ConnectionType.NETWORK
""",
        """UDID                                      SerialNumber    NAME        MarketName             ProductVersion    ConnType
00008030-0009398422F3C02E  V149104TF2      iPad gen 9   iPad (9th generation)  18.5  ConnectionType.USB
eb6b13cc453f5a53ef07ff7149858a8635d18c10  F17VXQA8JCLH    iPhone X     iPhone X               16.7.12  ConnectionType.NETWORK
""",
        # tidevice under Python 3.11 or older prints the ConnType value; names can be Vietnamese.
        """UDID                       SerialNumber    NAME              MarketName    ProductVersion    ConnType
00008101-001405582801401E  F2LDX1Q0P5      iPhone của Trúc   iPhone 12     18.1              usb
eb6b13cc453f5a53ef07ff7149858a8635d18c10  F17VXQA8JCLH    iPhone X     iPhone X               16.7.12  network
""",
    ]
    calls = []

    def fake_run(*args, **kwargs):
        calls.append(kwargs)
        return types.SimpleNamespace(stdout=outputs.pop(0))

    try:
        lc._resolve_ios_tool = lambda name: "/fake/tidevice" if name == "tidevice" else None
        lc.subprocess.run = fake_run

        network_ids = lc._list_ios_device_ids()
        _assert_equal(
            network_ids,
            [],
            "network-paired iOS devices must not be discovered",
        )
        usb_ids = lc._list_ios_device_ids()
        _assert_equal(
            usb_ids,
            ["00008030-0009398422F3C02E"],
            "USB discovery must ignore network-paired rows",
        )
        _assert_equal(
            lc._list_ios_device_ids(),
            ["00008101-001405582801401E"],
            "a plain 'usb' ConnType (tidevice on Python 3.11 or older) must be discovered",
        )
        _assert(all(call.get("encoding") == "utf-8" and call.get("env", {}).get("PYTHONIOENCODING") == "utf-8" for call in calls),
                "tidevice list must run and be read as UTF-8 (Windows device names)")
        source = (ROOT / "Log_checker.py").read_text(encoding="utf-8", errors="ignore")
        _assert(
            "selected_ids = ids or network_ids" not in source,
            "iOS discovery must not fall back to network-paired IDs",
        )
    finally:
        lc._resolve_ios_tool = original_resolve
        lc.subprocess.run = original_run


def test_ios_discovery_grace_contract() -> None:
    """A transient empty tidevice poll must not flap the connected-device UI."""
    device_id = "00008120-001C0D3C0C61A01E"
    original_missing = dict(lc.ios_device_missing_polls)
    try:
        lc.ios_device_missing_polls.clear()
        _assert_equal(
            lc._stabilize_ios_device_ids({device_id}, set()),
            {device_id},
            "observed iOS device was not retained",
        )
        _assert_equal(
            lc._stabilize_ios_device_ids(set(), {device_id}),
            {device_id},
            "first empty discovery poll incorrectly disconnected iOS device",
        )
        _assert_equal(
            lc._stabilize_ios_device_ids(set(), {device_id}),
            {device_id},
            "second empty discovery poll incorrectly disconnected iOS device",
        )
        _assert_equal(
            lc._stabilize_ios_device_ids(set(), {device_id}),
            set(),
            "device was retained after the discovery grace window",
        )
        _assert_equal(
            lc._stabilize_ios_device_ids({device_id}, set()),
            {device_id},
            "device was not rediscovered after a real disconnect",
        )
    finally:
        lc.ios_device_missing_polls.clear()
        lc.ios_device_missing_polls.update(original_missing)


def test_ios_reader_liveness_contract() -> None:
    """A streaming iOS reader survives discovery misses; silent stale ones stop; stalled ones restart."""
    source = (ROOT / "Log_checker.py").read_text(encoding="utf-8", errors="ignore")
    manager = source.split("def device_manager():", 1)[1].split("def _append_package_log_row", 1)[0]
    _assert("observed_ids = _observe_ios_device_ids()" in manager, "discovery must go through the throttled helper")
    _assert("_ios_readers_to_stop(observed_ids, time.time())" in manager, "reader decisions must use the tested helper")
    _assert("did not in ids" not in manager, "iOS discovery must not stop a live reader on one missing row")
    _assert("ids.difference_update(stale_reader_ids)" in manager, "stale iOS devices must be removed from the UI")
    _assert("set(active_ios_log_readers) - stale_reader_ids" in manager, "live iOS readers must stay visible during discovery grace")
    _assert("set(active_ios_log_processes) - stale_reader_ids" in manager, "live iOS processes must stay visible during discovery grace")
    _assert('env=dict(os.environ, PYTHONUNBUFFERED="1")' in source, "tidevice output must be unbuffered")

    class FakeProc:
        def __init__(self, code=None):
            self.code = code

        def poll(self):
            return self.code

    class FakeThread:
        def __init__(self, alive=True):
            self.alive = alive

        def is_alive(self):
            return self.alive

    state_names = ("active_ios_log_readers", "active_ios_log_processes", "active_ios_log_started_at", "active_ios_log_last_seen", "ios_device_missing_polls")
    saved = {name: dict(getattr(lc, name)) for name in state_names}
    saved_cache = dict(lc.ios_discovery_cache)
    saved_list = lc._list_ios_device_ids
    now = 10_000.0
    try:
        for name in state_names:
            getattr(lc, name).clear()

        def reader(did, started, last_seen, proc_code=None, alive=True, misses=0):
            lc.active_ios_log_readers[did] = FakeThread(alive)
            lc.active_ios_log_processes[did] = FakeProc(proc_code)
            lc.active_ios_log_started_at[did] = started
            lc.active_ios_log_last_seen[did] = last_seen
            if misses:
                lc.ios_device_missing_polls[did] = misses

        grace = lc.IOS_DEVICE_MISSING_GRACE_POLLS + 1
        reader("streaming-missing", now - 600, now - 2, misses=grace)    # discovery lost it, logs still flowing
        reader("silent-missing", now - 600, now - 60, misses=grace)      # unplugged: no logs, not discovered
        reader("stalled", now - 600, now - 45)                           # connected but silent 45 s
        reader("quiet", now - 600, now - 12)                             # short quiet period
        reader("just-started", now - 5, now - 5)                         # still warming up
        reader("dead", now - 600, now - 1, proc_code=1)                  # process exited
        lc.active_ios_log_processes["orphan"] = FakeProc(None)           # process without a reader thread
        observed = {"stalled", "quiet", "just-started", "dead", "orphan"}
        with lc.lock:
            stops, stale = lc._ios_readers_to_stop(observed, now)
        reasons = {did: reason for did, reason in stops}
        _assert_equal(stale, {"silent-missing"}, "only the silent, undiscovered reader is stale")
        _assert("streaming-missing" not in reasons, "a reader still receiving logs must survive discovery misses")
        _assert_equal(reasons.get("silent-missing"), "missing from discovery", "an unplugged silent reader must stop")
        _assert(str(reasons.get("stalled", "")).startswith("stalled: no logs for 45s"), f"a stuck reader must restart: {reasons}")
        _assert("quiet" not in reasons and "just-started" not in reasons, "short quiet periods must not restart a reader")
        _assert_equal(reasons.get("dead"), "dead", "an exited reader must restart")
        _assert_equal(reasons.get("orphan"), "orphan process", "an orphan process must stop")

        # Discovery is skipped while every reader streams, and runs again when one goes quiet.
        for name in state_names:
            getattr(lc, name).clear()
        calls = []
        lc._list_ios_device_ids = lambda: calls.append(1) or ["phone"]
        lc.ios_discovery_cache.update(at=0.0, ids=set())
        reader("phone", now - 600, now - 1)
        _assert_equal(lc._observe_ios_device_ids(now), {"phone"}, "first discovery must run")
        _assert_equal(lc._observe_ios_device_ids(now + 5), {"phone"}, "cached discovery result is wrong")
        _assert_equal(len(calls), 1, "discovery must be skipped while the reader streams")
        _assert_equal(lc._observe_ios_device_ids(now + lc.IOS_DISCOVERY_SLOW_INTERVAL_SECONDS + 1), {"phone"}, "slow discovery result is wrong")
        _assert_equal(len(calls), 2, "discovery must still run every IOS_DISCOVERY_SLOW_INTERVAL_SECONDS")
        lc.active_ios_log_last_seen["phone"] = now - 30
        lc._observe_ios_device_ids(now + lc.IOS_DISCOVERY_SLOW_INTERVAL_SECONDS + 2)
        _assert_equal(len(calls), 3, "discovery must run right away when a reader goes quiet")
    finally:
        lc._list_ios_device_ids = saved_list
        lc.ios_discovery_cache.clear()
        lc.ios_discovery_cache.update(saved_cache)
        for name in state_names:
            getattr(lc, name).clear()
            getattr(lc, name).update(saved[name])


def test_android_logcat_reconnect_cursor_contract() -> None:
    """Continuous Android streams must start near now, not at the ring-buffer head."""
    command = lc._android_logcat_stream_command("android-device")
    _assert("-T" in command, "Android logcat reader has no start cursor")
    cursor_index = command.index("-T") + 1
    cursor = command[cursor_index]
    _assert(re.fullmatch(r"\d{2}-\d{2} \d{2}:\d{2}:\d{2}\.000", cursor), "invalid Android logcat cursor")
    package_command = lc._android_logcat_stream_command("android-device", pid="1234")
    _assert("--pid=1234" in package_command, "Package Log lost the PID filter")
    _assert(package_command[cursor_index - 1] == "-T", "Package Log lost the start cursor")


def test_package_consumer_replacement_guard() -> None:
    """A stopped/replaced Package Log process must not append its tail."""
    original_platform = lc.active_platform
    original_target = lc.target_package_name
    original_rows = list(lc.package_log_cache)
    original_processes = dict(lc.active_logcat_processes)
    original_dedup_seen = {name: set(values) for name, values in lc.record_dedup_seen.items()}
    original_dedup_order = {name: list(values) for name, values in lc.record_dedup_order.items()}
    try:
        lc.active_platform = "android"
        lc.target_package_name = "com.example.current"
        lc.package_log_cache.clear()
        lc.active_logcat_processes.clear()
        lc._clear_record_dedup("package")
        old_process = type("FakeProcess", (), {"stdout": io.StringIO(
            "09-29 14:00:00.000  1  1 I Unity: stale row\n"
        )})()
        replacement_process = type("FakeProcess", (), {"stdout": io.StringIO()})()
        lc.active_logcat_processes["android-device"] = replacement_process
        lc.package_log_consumer("android-device", old_process)
        _assert_equal(len(lc.package_log_cache), 0, "stale Package Log consumer appended after replacement")
    finally:
        lc.active_platform = original_platform
        lc.target_package_name = original_target
        lc.package_log_cache.clear()
        lc.package_log_cache.extend(original_rows)
        lc.active_logcat_processes.clear()
        lc.active_logcat_processes.update(original_processes)
        for name in lc.record_dedup_seen:
            lc.record_dedup_seen[name].clear()
            lc.record_dedup_order[name].clear()
        for name, values in original_dedup_seen.items():
            lc.record_dedup_seen[name].update(values)
            lc.record_dedup_order[name].extend(original_dedup_order[name])


def test_clear_does_not_reopen_replay_dedup_contract() -> None:
    """Clear All must not erase the replay index while live readers continue."""
    source = (ROOT / "Log_checker.py").read_text(encoding="utf-8", errors="ignore")
    clear_block = source.split("@socketio.on('clear_all_logs')", 1)[1].split(
        "@socketio.on('start_validation')", 1
    )[0]
    platform_reset_block = source.split("def _reset_runtime_for_platform_switch():", 1)[1].split(
        "@socketio.on('set_platform')", 1
    )[0]
    _assert("_clear_record_dedup()" not in clear_block, "Clear All reopens exact replay duplicates")
    _assert("_clear_record_dedup()" not in platform_reset_block, "platform reset reopens exact replay duplicates")
    _assert(
        "Queue(maxsize=PACKAGE_LOG_DB_QUEUE_MAX_ITEMS)" in source,
        "Package Log database queue is not bounded",
    )


def test_ios_package_frame_buffer_has_memory_guard() -> None:
    """An unterminated iOS relay frame must not grow without bound."""
    original_platform = lc.active_platform
    original_frames = dict(lc.active_ios_package_log_frame_buffers)
    original_modes = dict(lc.active_ios_package_log_stream_modes)
    try:
        lc.active_platform = "ios"
        lc.active_ios_package_log_frame_buffers.clear()
        lc.active_ios_package_log_stream_modes.clear()
        lc.process_ios_package_log_stream_chunk(
            "ios-device",
            "x" * (lc.MAX_IOS_PACKAGE_LOG_BUFFER_CHARS + 1),
        )
        _assert(
            len(lc.active_ios_package_log_frame_buffers.get("ios-device", ""))
            <= lc.MAX_IOS_PACKAGE_LOG_BUFFER_CHARS,
            "unterminated iOS Package Log frame exceeded its memory limit",
        )
    finally:
        lc.active_platform = original_platform
        lc.active_ios_package_log_frame_buffers.clear()
        lc.active_ios_package_log_frame_buffers.update(original_frames)
        lc.active_ios_package_log_stream_modes.clear()
        lc.active_ios_package_log_stream_modes.update(original_modes)


def test_android_tracking_stream_reassembles_wrapped_records() -> None:
    """Wrapped Unity TrackingService JSON must reach every Android event tab."""
    original_platform = lc.active_platform
    original_paused = lc.is_paused
    original_validator_active = lc.validator_active
    original_emit = lc.socketio.emit
    original_callback_rows = list(lc.callback_ad_logs)
    original_validator_rows = list(lc.validator_results)
    original_specific_rows = list(lc.event_log_cache)
    original_specific_results = list(lc.specific_event_results)
    original_buffer = dict(lc.incomplete_android_event_logs)
    original_dedup_seen = {name: set(values) for name, values in lc.record_dedup_seen.items()}
    original_dedup_order = {name: list(values) for name, values in lc.record_dedup_order.items()}
    try:
        lc.active_platform = "android"
        lc.is_paused = False
        lc.validator_active = True
        lc.socketio.emit = lambda *_args, **_kwargs: None
        lc.callback_ad_logs.clear()
        lc.validator_results.clear()
        lc.event_log_cache.clear()
        lc.specific_event_results.clear()
        lc.incomplete_android_event_logs.clear()
        lc._clear_record_dedup()

        first = (
            '09-28 14:43:16.087  6927  7783 I Unity : [Tracking] '
            'TrackingService->Track: {"EventName":"ad_impression",'
        )
        second = (
            '"params":{"ad_platform":"ironsource","ad_network":"pangle",'
            '"ad_format":"banner","value":7.428e-05}}'
        )
        lc._process_android_runtime_line(first, "android-device")
        _assert_equal(len(lc.event_log_cache), 0, "incomplete Android event was emitted too early")
        lc._process_android_runtime_line(second, "android-device")

        _assert_equal(len(lc.callback_ad_logs), 1, "wrapped Android event missing from Callback & Ads")
        _assert_equal(len(lc.validator_results), 1, "wrapped Android event missing from Validator")
        _assert_equal(len(lc.event_log_cache), 1, "wrapped Android event missing from Specific Validator")
        _assert_equal(lc.callback_ad_logs[-1]["event_name"], "ad_impression", "wrapped event name changed")
    finally:
        lc.active_platform = original_platform
        lc.is_paused = original_paused
        lc.validator_active = original_validator_active
        lc.socketio.emit = original_emit
        lc.callback_ad_logs.clear()
        lc.callback_ad_logs.extend(original_callback_rows)
        lc.validator_results.clear()
        lc.validator_results.extend(original_validator_rows)
        lc.event_log_cache.clear()
        lc.event_log_cache.extend(original_specific_rows)
        lc.specific_event_results.clear()
        lc.specific_event_results.extend(original_specific_results)
        lc.incomplete_android_event_logs.clear()
        lc.incomplete_android_event_logs.update(original_buffer)
        for name in lc.record_dedup_seen:
            lc.record_dedup_seen[name].clear()
            lc.record_dedup_order[name].clear()
        for name, values in original_dedup_seen.items():
            lc.record_dedup_seen[name].update(values)
            lc.record_dedup_order[name].extend(original_dedup_order[name])


def test_ios_tracking_stream_reassembles_repeated_header_wrap() -> None:
    """A wrapped iOS TrackingService event with a repeated header is recorded."""
    original_platform = lc.active_platform
    original_paused = lc.is_paused
    original_validator_active = lc.validator_active
    original_emit = lc.socketio.emit
    original_validator_rows = list(lc.validator_results)
    original_specific_rows = list(lc.event_log_cache)
    original_specific_results = list(lc.specific_event_results)
    original_buffer = dict(lc.incomplete_ios_event_logs)
    original_dedup_seen = {name: set(values) for name, values in lc.record_dedup_seen.items()}
    original_dedup_order = {name: list(values) for name, values in lc.record_dedup_order.items()}
    try:
        lc.active_platform = "ios"
        lc.is_paused = False
        lc.validator_active = True
        lc.socketio.emit = lambda *_args, **_kwargs: None
        lc.validator_results.clear()
        lc.event_log_cache.clear()
        lc.specific_event_results.clear()
        lc.incomplete_ios_event_logs.clear()
        lc._clear_record_dedup()

        first = (
            'Sep 29 13:47:22 Galaxy-iphone CatRestaurant(UnityFramework)[71830] <Notice>: '
            '[Tracking] TrackingService->Track: '
            '{"EventName":"loading_to_home","params":{"time":4.379315,'
            '"level":3,"m'
        )
        second = (
            'Sep 29 13:47:22 Galaxy-iphone CatRestaurant(UnityFramework)[71830] <Notice>: '
            '[Tracking] TrackingService->Track: ode_game":"null"}}'
        )

        lc._process_ios_runtime_line(first, "ios-device")
        _assert_equal(len(lc.validator_results), 0, "incomplete iOS event was emitted too early")
        lc._process_ios_runtime_line(second, "ios-device")

        _assert_equal(len(lc.validator_results), 1, "wrapped iOS event missing from Validator")
        _assert_equal(len(lc.event_log_cache), 1, "wrapped iOS event missing from Specific Validator")
        _assert_equal(
            lc.validator_results[-1]["event_name"],
            "loading_to_home",
            "wrapped iOS event name changed",
        )
        _assert_equal(
            lc.validator_results[-1]["details"].count("mode_game"),
            1,
            "wrapped iOS event JSON was not joined at the split point",
        )
    finally:
        lc.active_platform = original_platform
        lc.is_paused = original_paused
        lc.validator_active = original_validator_active
        lc.socketio.emit = original_emit
        lc.validator_results.clear()
        lc.validator_results.extend(original_validator_rows)
        lc.event_log_cache.clear()
        lc.event_log_cache.extend(original_specific_rows)
        lc.specific_event_results.clear()
        lc.specific_event_results.extend(original_specific_results)
        lc.incomplete_ios_event_logs.clear()
        lc.incomplete_ios_event_logs.update(original_buffer)
        for name in lc.record_dedup_seen:
            lc.record_dedup_seen[name].clear()
            lc.record_dedup_order[name].clear()
        for name, values in original_dedup_seen.items():
            lc.record_dedup_seen[name].update(values)
            lc.record_dedup_order[name].extend(original_dedup_order[name])


class _PackageLogStateGuard:
    """Snapshot and restore the Package Log globals a protocol test touches."""

    NAMES = (
        "active_platform", "target_package_name", "active_package_log_session_id",
        "package_log_seq", "package_log_stream_id", "package_log_last_emitted_seq",
    )

    def __enter__(self):
        self.values = {name: getattr(lc, name) for name in self.NAMES}
        self.rows = list(lc.package_log_cache)
        self.dedup_seen = {name: set(values) for name, values in lc.record_dedup_seen.items()}
        self.dedup_order = {name: list(values) for name, values in lc.record_dedup_order.items()}
        self.emit = lc.socketio.emit
        self.emitted = []
        lc.socketio.emit = lambda event, payload=None, **kw: self.emitted.append((event, payload, kw.get("to")))
        lc.package_log_cache.clear()
        lc._drain_package_log_db_queue()
        lc._clear_record_dedup("package")
        lc.active_platform = "android"
        lc.active_package_log_session_id = None
        return self

    def __exit__(self, *exc):
        lc.socketio.emit = self.emit
        lc._drain_package_log_db_queue()
        for name, value in self.values.items():
            setattr(lc, name, value)
        lc.package_log_cache.clear()
        lc.package_log_cache.extend(self.rows)
        for name in lc.record_dedup_seen:
            lc.record_dedup_seen[name].clear()
            lc.record_dedup_order[name].clear()
        for name, values in self.dedup_seen.items():
            lc.record_dedup_seen[name].update(values)
            lc.record_dedup_order[name].extend(self.dedup_order[name])
        return False

    def events(self, name):
        return [payload for event, payload, _to in self.emitted if event == name]


def _start_package_stream_for_test(package_id="com.harness.package"):
    with lc.lock:
        lc.target_package_name = package_id
        return lc._bump_package_log_stream_locked()


def test_package_log_delta_sends_only_new_rows() -> None:
    """Live rows reach the UI once, in seq order, in chunks, without the raw copy."""
    with _PackageLogStateGuard() as guard:
        stream_id = _start_package_stream_for_test()
        total = lc.PACKAGE_LOG_DELTA_CHUNK_ROWS * 2 + 500
        for index in range(total):
            lc._append_package_log_row("harness-device", f"raw line {index}", "10-20 10:00:00.000",
                                       "10:00:00.000", "I", "Tag", f"message {index}", False, "123", "456")
        _assert_equal(lc._emit_pending_package_log_rows(), total, "emitter did not send every new row")
        deltas = guard.events("package_log_delta")
        _assert_equal(len(deltas), 3, "rows were not split into ordered chunks")
        seqs = [row["seq"] for payload in deltas for row in payload["rows"]]
        _assert_equal(len(seqs), total, "a delta row was skipped")
        _assert_equal(seqs, list(range(seqs[0], seqs[0] + total)), "delta seq order has a gap")
        _assert(all(payload["stream"] == stream_id for payload in deltas), "delta carries the wrong stream")
        first_row = deltas[0]["rows"][0]
        _assert("log" not in first_row, "delta rows must not carry the duplicate raw log")
        _assert_equal((first_row["pid"], first_row["tid"]), ("123", "456"), "pid/tid missing from the delta row")
        _assert_equal(lc._emit_pending_package_log_rows(), 0, "an already sent row was emitted again")
        _assert_equal(len(guard.events("package_log_delta")), 3, "no-op pass emitted a delta")


def test_package_log_reset_and_sync_protocol() -> None:
    """Reconnecting clients replay missed rows; a new stream or an old gap is reported."""
    with _PackageLogStateGuard() as guard:
        stream_id = _start_package_stream_for_test()
        for index in range(30):
            lc._append_package_log_row("harness-device", f"sync raw {index}", message=f"sync {index}")
        lc._emit_pending_package_log_rows()
        first_seq = lc.package_log_cache[0]["seq"]

        def sync(data):
            guard.emitted.clear()
            with lc.app.test_request_context("/"):
                lc.request.sid = "harness-sid"
                lc.handle_package_log_sync(data)
            return guard.emitted

        emitted = sync({"stream": stream_id, "since_seq": first_seq + 19})
        rows = [row for event, payload, to in emitted if event == "package_log_delta" for row in payload["rows"]]
        _assert_equal([row["seq"] for row in rows], list(range(first_seq + 20, first_seq + 30)), "sync replayed the wrong rows")
        _assert(all(to == "harness-sid" for _event, _payload, to in emitted), "sync reply must go only to the requesting client")
        _assert(all(payload["sync"] for event, payload, _to in emitted if event == "package_log_delta"), "sync reply is not marked")

        emitted = sync({"stream": stream_id - 1, "since_seq": first_seq + 25})
        _assert_equal(emitted[0][0], "package_log_reset", "a client on an old stream must be reset first")
        rows = [row for event, payload, _to in emitted if event == "package_log_delta" for row in payload["rows"]]
        _assert_equal(len(rows), 30, "a reset client must receive the whole current stream")

        for _ in range(5):
            lc.package_log_cache.popleft()
        emitted = sync({"stream": stream_id, "since_seq": first_seq})
        delta = next(payload for event, payload, _to in emitted if event == "package_log_delta")
        _assert(delta["gap"], "rows older than the cache window must be reported as a gap")

        lc._emit_package_log_reset()
        reset = guard.events("package_log_reset")[-1]
        _assert_equal(reset["stream"], stream_id + 1, "reset did not start a new stream")
        lc._append_package_log_row("harness-device", "after reset", message="after reset")
        _assert_equal(lc.package_log_cache[-1]["stream"], stream_id + 1, "new rows must follow the new stream")


def test_package_log_raw_and_db_seq_contract() -> None:
    """Raw logs are fetched on demand; SQLite rows store the same seq."""
    with _PackageLogStateGuard():
        _start_package_stream_for_test()
        lc.active_package_log_session_id = 987654
        lc._append_package_log_row("harness-device", "RAW-ONLY-PAYLOAD full record", message="short message")
        seq = lc.package_log_cache[-1]["seq"]
        queued = lc.package_log_db_queue.get_nowait()
        _assert_equal(len(queued), 11, "DB row tuple must match the 11 INSERT columns")
        _assert_equal(queued[-1], seq, "DB row must carry the live seq")
        response = lc.app.test_client().get(f"/api/package-log/raw?seq={seq}")
        _assert_equal(response.status_code, 200, "raw API must find a live row")
        _assert_equal(response.get_json()["raw_log"], "RAW-ONLY-PAYLOAD full record", "raw API returned the wrong record")

    with tempfile.TemporaryDirectory() as temp_dir:
        legacy_db = os.path.join(temp_dir, "legacy.sqlite3")
        conn = lc.sqlite3.connect(legacy_db)
        conn.execute(
            "CREATE TABLE package_log_entries (id INTEGER PRIMARY KEY AUTOINCREMENT, session_id INTEGER NOT NULL, "
            "created_at REAL NOT NULL, time_display TEXT, device_id TEXT, device_name TEXT, level TEXT, tag TEXT, "
            "message TEXT, raw_log TEXT, is_error INTEGER NOT NULL DEFAULT 0)"
        )
        conn.execute("INSERT INTO package_log_entries (session_id, created_at, message) VALUES (1, 1.0, 'old row')")
        conn.commit()
        conn.close()
        original_path = lc.PACKAGE_LOG_DB_PATH
        try:
            lc.PACKAGE_LOG_DB_PATH = legacy_db
            lc._init_package_log_db()
            lc._init_package_log_db()
        finally:
            lc.PACKAGE_LOG_DB_PATH = original_path
        conn = lc.sqlite3.connect(legacy_db)
        columns = {row[1] for row in conn.execute("PRAGMA table_info(package_log_entries)")}
        kept = conn.execute("SELECT message FROM package_log_entries").fetchall()
        conn.close()
        _assert("seq" in columns, "existing history DB was not migrated with a seq column")
        _assert_equal(kept, [("old row",)], "migration must keep existing history rows")


def _legacy_free_package_db(path: str) -> None:
    original_path = lc.PACKAGE_LOG_DB_PATH
    try:
        lc.PACKAGE_LOG_DB_PATH = path
        lc._init_package_log_db()
    finally:
        lc.PACKAGE_LOG_DB_PATH = original_path


def test_package_log_db_writer_survives_write_errors() -> None:
    """A failing SQLite write must be retried, not end the writer thread."""
    original_path = lc.PACKAGE_LOG_DB_PATH
    original_connect = lc._get_package_db_connection
    original_dropped = lc.package_log_db_dropped_rows
    original_error = lc.package_log_db_last_error
    with tempfile.TemporaryDirectory() as temp_dir:
        db_path = os.path.join(temp_dir, "writer.sqlite3")
        _legacy_free_package_db(db_path)
        failures = {"left": 2, "seen": []}

        def flaky_connect():
            if failures["left"] > 0:
                failures["left"] -= 1
                raise lc.sqlite3.OperationalError("database is locked")
            return original_connect()

        lc._drain_package_log_db_queue()
        lc.package_log_db_writer_stop.clear()
        writer = None
        try:
            lc.PACKAGE_LOG_DB_PATH = db_path
            lc._get_package_db_connection = flaky_connect
            total = lc.PACKAGE_LOG_DB_BATCH_ROWS * 2 + 37
            for index in range(total):
                lc._enqueue_package_log_db_row((1, 1.0, "t", "d", "dn", "I", "Tag", f"m{index}", f"r{index}", 0, index + 1))
            writer = threading.Thread(target=lc._package_log_db_writer, daemon=True)
            writer.start()
            deadline = time.time() + 20
            stored = 0
            while time.time() < deadline:
                if lc.package_log_db_last_error:
                    failures["seen"].append(lc.package_log_db_last_error)
                conn = lc.sqlite3.connect(db_path)
                stored = conn.execute("SELECT COUNT(*) FROM package_log_entries").fetchone()[0]
                conn.close()
                if stored >= total:
                    break
                time.sleep(0.2)
            _assert_equal(stored, total, "writer lost rows after transient SQLite errors")
            _assert(failures["seen"], "writer did not expose the SQLite error to the UI state")
            _assert_equal(lc.package_log_db_last_error, "", "writer did not clear the error after recovering")
            conn = lc.sqlite3.connect(db_path)
            seqs = [row[0] for row in conn.execute("SELECT seq FROM package_log_entries ORDER BY id")]
            conn.close()
            _assert_equal(seqs, list(range(1, total + 1)), "writer changed the row order while retrying")
            state = lc.package_log_db_writer_state
            _assert(state["flushed_rows"] >= total and state["last_flush_rows"] > 0 and state["last_flush"] > 0,
                    "writer health for diagnostics was not recorded")
        finally:
            lc.package_log_db_writer_stop.set()
            if writer is not None:
                writer.join(timeout=5)
            lc.package_log_db_writer_stop.clear()
            lc._get_package_db_connection = original_connect
            lc.PACKAGE_LOG_DB_PATH = original_path
            lc.package_log_db_dropped_rows = original_dropped
            lc.package_log_db_last_error = original_error
            lc._drain_package_log_db_queue()


def test_package_log_db_drop_diagnostics() -> None:
    """When the history queue is full, app.log says why; the warning counts the current session only."""
    original_queue = lc.package_log_db_queue
    original_dropped = lc.package_log_db_dropped_rows
    original_logged_at = lc._package_log_db_drop_logged_at
    records = []

    class _Capture(logging.Handler):
        def emit(self, record):
            records.append(record.getMessage())

    handler = _Capture(level=logging.WARNING)
    root = logging.getLogger()
    root.addHandler(handler)
    try:
        lc.package_log_db_queue = lc.Queue(maxsize=2)
        lc.package_log_db_dropped_rows = 0
        lc._package_log_db_drop_logged_at = 0.0
        for index in range(6):
            lc._enqueue_package_log_db_row((1, 1.0, "t", "d", "dn", "I", "Tag", f"m{index}", f"r{index}", 0, index + 1))
        _assert_equal(lc.package_log_db_dropped_rows, 4, "full queue must drop the oldest rows")
        drops = [line for line in records if line.startswith("Package Log DB queue full")]
        _assert_equal(len(drops), 1, "the drop warning must be throttled to one line per interval")
        for field in ("dropped=1", "queued=", "enqueued=", "flushed=", "writer_loop_age=", "last_flush_age=", "last_error=", "platform="):
            _assert(field in drops[0], f"drop warning is missing {field}: {drops[0]}")
        _assert(lc._log_package_log_db_drop(now=lc._package_log_db_drop_logged_at + lc.PACKAGE_LOG_DB_DROP_LOG_INTERVAL_SECONDS + 1),
                "the drop warning must repeat after the interval")
    finally:
        root.removeHandler(handler)
        lc.package_log_db_queue = original_queue
        lc.package_log_db_dropped_rows = original_dropped
        lc._package_log_db_drop_logged_at = original_logged_at
    source = (ROOT / "Log_checker.py").read_text(encoding="utf-8")
    start = source.index("def spl(d):")
    handler_text = source[start:source.index("def handle_package_log_sync", start)]
    _assert("active_package_log_session_id = _start_package_log_session(pid)\n"
            "            # The \"rows not saved\" warning counts rows of the current session only.\n"
            "            package_log_db_dropped_rows = 0" in handler_text,
            "a new Package Log session must reset the not-saved count")


def test_package_log_older_rows_and_db_status() -> None:
    """Scroll-back pages come from SQLite in seq order; DB problems reach the UI."""
    original_path = lc.PACKAGE_LOG_DB_PATH
    with tempfile.TemporaryDirectory() as temp_dir:
        db_path = os.path.join(temp_dir, "older.sqlite3")
        _legacy_free_package_db(db_path)
        conn = lc.sqlite3.connect(db_path)
        conn.executemany(
            "INSERT INTO package_log_entries (session_id, created_at, time_display, device_id, device_name, level, tag, "
            "message, raw_log, is_error, seq) VALUES (?, 1.0, '10:00:00.000', 'dev', 'Dev', 'I', 'Tag', ?, ?, 0, ?)",
            [(7, f"message {seq}", f"raw {seq}", seq) for seq in range(1, 5001)]
            + [(8, f"other {seq}", f"raw other {seq}", seq) for seq in range(5001, 5101)],
        )
        conn.commit()
        conn.close()
        try:
            lc.PACKAGE_LOG_DB_PATH = db_path
            client = lc.app.test_client()
            page = client.get("/api/package-log/older?before_seq=3001&limit=1000&session_id=7").get_json()
            seqs = [row["seq"] for row in page["rows"]]
            _assert_equal(seqs, list(range(2001, 3001)), "older page must be the rows just before before_seq, oldest first")
            _assert(page["has_more"], "older page must report that more rows exist")
            _assert("raw_log" not in page["rows"][0], "older rows must not carry the raw log")
            last = client.get("/api/package-log/older?before_seq=501&limit=1000&session_id=7").get_json()
            _assert_equal([row["seq"] for row in last["rows"]], list(range(1, 501)), "first page of the session is wrong")
            _assert(not last["has_more"], "the start of the session must end scroll-back")
            other = client.get("/api/package-log/older?before_seq=5101&limit=10&session_id=7").get_json()
            _assert(all(row["message"].startswith("message") for row in other["rows"]), "older rows leaked from another session")
        finally:
            lc.PACKAGE_LOG_DB_PATH = original_path

    with _PackageLogStateGuard() as guard:
        original_dropped = lc.package_log_db_dropped_rows
        original_error = lc.package_log_db_last_error
        original_reported = lc._package_log_db_status_reported
        try:
            lc._package_log_db_status_reported = (lc.package_log_db_dropped_rows, lc.package_log_db_last_error)
            _assert(not lc._emit_package_log_db_status_if_changed(), "unchanged DB status must not be re-sent")
            lc.package_log_db_dropped_rows += 3
            lc.package_log_db_last_error = "OperationalError: database is locked"
            _assert(lc._emit_package_log_db_status_if_changed(), "DB status change was not sent")
            status = guard.events("package_log_db_status")[-1]
            _assert_equal(status["error"], "OperationalError: database is locked", "DB error missing from status")
            _start_package_stream_for_test()
            lc.active_package_log_session_id = 4242
            lc._emit_package_log_reset()
            _assert_equal(guard.events("package_log_reset")[-1]["session_id"], 4242, "reset must name the live session")
        finally:
            lc.package_log_db_dropped_rows = original_dropped
            lc.package_log_db_last_error = original_error
            lc._package_log_db_status_reported = original_reported


class _TempPackageDb:
    """Point Log_checker at a throwaway history DB (and retention file)."""

    def __enter__(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.path = os.path.join(self.temp_dir.name, "history.sqlite3")
        self.original = (lc.PACKAGE_LOG_DB_PATH, lc.active_package_log_session_id, lc.target_package_name)
        lc.PACKAGE_LOG_DB_PATH = self.path
        lc.active_package_log_session_id = None
        lc.target_package_name = ""
        return self

    def __exit__(self, *exc):
        lc.PACKAGE_LOG_DB_PATH, lc.active_package_log_session_id, lc.target_package_name = self.original
        self.temp_dir.cleanup()
        return False

    def connect(self):
        return lc.sqlite3.connect(self.path)


def _add_history_session(db, package_id, started_at, rows, status="stopped", with_row_count=True):
    conn = db.connect()
    cur = conn.execute(
        "INSERT INTO package_log_sessions (package_id, started_at, ended_at, status, row_count) VALUES (?, ?, ?, ?, ?)",
        (package_id, started_at, started_at + 60, status, rows if with_row_count else None),
    )
    session_id = cur.lastrowid
    conn.executemany(
        "INSERT INTO package_log_entries (session_id, created_at, message, raw_log, is_error, seq) VALUES (?, ?, ?, ?, 0, ?)",
        [(session_id, started_at + index, f"{package_id} {index}", "x" * 50, index + 1) for index in range(rows)],
    )
    conn.commit()
    conn.close()
    return session_id


def test_package_log_stuck_sessions_and_row_counts() -> None:
    """Startup closes crashed sessions; row counts are backfilled and kept by the writer."""
    with _TempPackageDb() as db:
        conn = db.connect()
        conn.execute(
            "CREATE TABLE package_log_sessions (id INTEGER PRIMARY KEY AUTOINCREMENT, package_id TEXT NOT NULL, "
            "started_at REAL NOT NULL, ended_at REAL, status TEXT NOT NULL DEFAULT 'running')"
        )
        conn.execute(
            "CREATE TABLE package_log_entries (id INTEGER PRIMARY KEY AUTOINCREMENT, session_id INTEGER NOT NULL, "
            "created_at REAL NOT NULL, time_display TEXT, device_id TEXT, device_name TEXT, level TEXT, tag TEXT, "
            "message TEXT, raw_log TEXT, is_error INTEGER NOT NULL DEFAULT 0)"
        )
        conn.execute("INSERT INTO package_log_sessions (package_id, started_at, status) VALUES ('crashed', 100.0, 'running')")
        conn.executemany(
            "INSERT INTO package_log_entries (session_id, created_at, message) VALUES (1, ?, 'row')",
            [(100.0 + index,) for index in range(7)],
        )
        conn.execute("INSERT INTO package_log_sessions (package_id, started_at, status) VALUES ('empty', 200.0, 'running')")
        conn.commit()
        conn.close()

        lc._init_package_log_db()
        conn = db.connect()
        crashed = conn.execute("SELECT status, ended_at, row_count FROM package_log_sessions WHERE id = 1").fetchone()
        empty = conn.execute("SELECT status, ended_at FROM package_log_sessions WHERE id = 2").fetchone()
        has_index = conn.execute(
            "SELECT 1 FROM sqlite_master WHERE type = 'index' AND name = 'idx_package_log_entries_session_seq'"
        ).fetchone()
        conn.close()
        _assert_equal(crashed[:2], ("interrupted", 106.0), "crashed session was not closed at its last row")
        _assert_equal(empty, ("interrupted", 200.0), "empty crashed session was not closed at its start")
        _assert(crashed[2] is None, "legacy session must wait for the backfill")
        _assert(has_index, "a small history DB must get the scroll-back index at startup")
        _assert_equal(lc._backfill_package_log_row_counts(), 2, "backfill did not fill the legacy sessions")
        conn = db.connect()
        _assert_equal(conn.execute("SELECT row_count FROM package_log_sessions WHERE id = 1").fetchone()[0], 7, "backfilled row count is wrong")
        conn.close()

        session_id = lc._start_package_log_session("live")
        lc._drain_package_log_db_queue()
        lc.package_log_db_writer_stop.clear()
        writer = threading.Thread(target=lc._package_log_db_writer, daemon=True)
        try:
            for index in range(lc.PACKAGE_LOG_DB_BATCH_ROWS + 3):
                lc._enqueue_package_log_db_row((session_id, 1.0, "t", "d", "dn", "I", "Tag", f"m{index}", f"r{index}", 0, index + 1))
            writer.start()
            deadline = time.time() + 15
            count = 0
            while time.time() < deadline:
                conn = db.connect()
                count = conn.execute("SELECT row_count FROM package_log_sessions WHERE id = ?", (session_id,)).fetchone()[0]
                conn.close()
                if count == lc.PACKAGE_LOG_DB_BATCH_ROWS + 3:
                    break
                time.sleep(0.2)
            _assert_equal(count, lc.PACKAGE_LOG_DB_BATCH_ROWS + 3, "writer did not keep the session row count")
        finally:
            lc.package_log_db_writer_stop.set()
            writer.join(timeout=5)
            lc.package_log_db_writer_stop.clear()
            lc._drain_package_log_db_queue()


def test_package_log_sessions_api_pages() -> None:
    with _TempPackageDb() as db:
        lc._init_package_log_db()
        for index in range(120):
            _add_history_session(db, f"pkg{index}", 1000.0 + index, 1)
        client = lc.app.test_client()
        first = client.get("/api/package-log/sessions?limit=50").get_json()
        _assert_equal((len(first["sessions"]), first["total"], first["has_more"]), (50, 120, True), "first session page is wrong")
        _assert_equal(first["sessions"][0]["package_id"], "pkg119", "sessions must be newest first")
        last = client.get("/api/package-log/sessions?limit=50&offset=100").get_json()
        _assert_equal((len(last["sessions"]), last["has_more"]), (20, False), "last session page is wrong")
        default = client.get("/api/package-log/sessions").get_json()
        _assert_equal(len(default["sessions"]), 120, "the history list must no longer stop at 50 sessions")


def test_package_log_retention_policy() -> None:
    """Retention deletes only old, finished sessions, and only after one confirmation."""
    with _TempPackageDb() as db:
        lc._init_package_log_db()
        now = time.time()
        day = 86400
        old_a = _add_history_session(db, "old-a", now - 30 * day, 40)
        old_b = _add_history_session(db, "old-b", now - 20 * day, 30)
        recent = _add_history_session(db, "recent", now - 2 * day, 20)
        running_old = _add_history_session(db, "running-old", now - 40 * day, 10, status="running")
        live_old = _add_history_session(db, "live-old", now - 50 * day, 10)
        lc.active_package_log_session_id = live_old

        refused = lc._apply_package_log_retention()
        _assert_equal(refused, {"ok": False, "error": "confirmation_required"}, "retention ran without the first confirmation")
        client = lc.app.test_client()
        _assert_equal(client.post("/api/package-log/retention/apply", json={}).status_code, 400, "apply API must require confirm")
        info = client.get("/api/package-log/maintenance").get_json()
        _assert_equal((info["cleanup"]["sessions"], info["cleanup"]["rows"]), (2, 70), "cleanup preview is wrong")
        _assert(not info["policy"]["confirmed"], "policy must start unconfirmed")

        result = client.post("/api/package-log/retention/apply", json={"confirm": True}).get_json()
        _assert_equal((result["deleted_sessions"], result["deleted_rows"]), (2, 70), "retention deleted the wrong amount")
        conn = db.connect()
        remaining = {row[0] for row in conn.execute("SELECT id FROM package_log_sessions")}
        orphan_rows = conn.execute(
            "SELECT COUNT(*) FROM package_log_entries WHERE session_id NOT IN (SELECT id FROM package_log_sessions)"
        ).fetchone()[0]
        conn.close()
        _assert_equal(remaining, {recent, running_old, live_old}, "retention touched a protected or recent session")
        _assert_equal(orphan_rows, 0, "retention left rows of deleted sessions behind")
        _assert(lc._load_package_log_retention()["confirmed"], "the confirmation was not remembered")
        _assert(lc._apply_package_log_retention()["ok"], "confirmed retention must run without asking again")

        original_usage = lc._package_log_db_usage
        try:
            lc._package_log_db_usage = lambda _conn: {"file_bytes": 10 * 1024 ** 3, "used_bytes": 10 * 1024 ** 3, "free_bytes": 0}
            lc.active_package_log_session_id = None
            conn = lc._get_package_db_connection()
            try:
                plan = lc._package_log_retention_plan(conn, lc._load_package_log_retention())
            finally:
                conn.close()
            reasons = [(item["id"], item["reason"]) for item in plan["sessions"]]
            _assert(all(item_id != running_old for item_id, _ in reasons), "size policy chose a running session")
            _assert_equal(reasons[0], (live_old, "age"), "an old finished session must go first")
            _assert(any(reason == "size" for _, reason in reasons), "over-size history did not select sessions by size")
        finally:
            lc._package_log_db_usage = original_usage


def test_package_log_compact_api() -> None:
    with _TempPackageDb() as db:
        lc._init_package_log_db()
        conn = db.connect()
        conn.execute("DROP INDEX IF EXISTS idx_package_log_entries_session_seq")
        conn.commit()
        conn.close()
        _add_history_session(db, "compact", time.time(), 50)
        client = lc.app.test_client()
        _assert_equal(client.post("/api/package-log/compact", json={}).status_code, 400, "compact must require confirm")
        lc.target_package_name = "com.capturing.now"
        _assert_equal(client.post("/api/package-log/compact", json={"confirm": True}).status_code, 409, "compact must refuse while capturing")
        lc.target_package_name = ""
        response = client.post("/api/package-log/compact", json={"confirm": True})
        _assert_equal(response.status_code, 200, "compact failed on an idle history")
        conn = db.connect()
        has_index = conn.execute(
            "SELECT 1 FROM sqlite_master WHERE type = 'index' AND name = 'idx_package_log_entries_session_seq'"
        ).fetchone()
        rows = conn.execute("SELECT COUNT(*) FROM package_log_entries").fetchone()[0]
        conn.close()
        _assert(has_index, "compact did not build the scroll-back index")
        _assert_equal(rows, 50, "compact changed the stored rows")


class _SpecificStateGuard:
    """Snapshot and restore Specific Validator globals; capture its emits."""

    NAMES = (
        "specific_event_results", "specific_event_pending", "specific_event_seq",
        "specific_event_name_filters", "specific_event_params_filters", "is_paused", "active_platform",
    )

    def __enter__(self):
        self.values = {name: getattr(lc, name) for name in self.NAMES}
        self.cache = list(lc.event_log_cache)
        self.dedup_seen = set(lc.record_dedup_seen["specific"])
        self.dedup_order = list(lc.record_dedup_order["specific"])
        self.emit = lc.socketio.emit
        self.emitted = []
        lc.socketio.emit = lambda event, payload=None, **kw: self.emitted.append((event, payload, kw.get("to")))
        lc.event_log_cache.clear()
        lc._clear_record_dedup("specific")
        lc.specific_event_results = []
        lc.specific_event_pending = []
        lc.is_paused = False
        lc.active_platform = "android"
        return self

    def __exit__(self, *exc):
        lc.socketio.emit = self.emit
        for name, value in self.values.items():
            setattr(lc, name, value)
        lc.event_log_cache.clear()
        lc.event_log_cache.extend(self.cache)
        lc.record_dedup_seen["specific"].clear()
        lc.record_dedup_seen["specific"].update(self.dedup_seen)
        lc.record_dedup_order["specific"].clear()
        lc.record_dedup_order["specific"].extend(self.dedup_order)
        return False

    def events(self, name):
        return [payload for event, payload, _to in self.emitted if event == name]


def _feed_specific_events(count, start=0):
    params = {f"param_{k}": f"value_{k}" for k in range(8)}
    for index in range(start, start + count):
        name = "ad_load" if index % 3 else "session_start_customs"
        line = (
            f"Oct 20 16:43:{index % 60:02d} iPhone-12 TrainIdle(UnityFramework)[5706] <Notice>: [Tracking] "
            "TrackingService->Track: " + json.dumps({"EventName": name, "params": dict(params, seq=index)})
        )
        event_name, event_params, json_string = lc.find_and_parse_event(line)
        lc.cache_specific_event_log(event_name, event_params, json_string, line, "ios-device")


def test_specific_validator_delta_matches_full_rebuild() -> None:
    """Rows sent as deltas must be exactly the rows a full rebuild produces.

    Same validation, same formatted JSON HTML and the untouched raw log, so
    the parsed-JSON column can still be compared with the raw log column.
    """
    with _SpecificStateGuard() as guard:
        lc.specific_event_name_filters = ["ad_", "session_"]
        lc.specific_event_params_filters = []
        total = lc.event_log_cache.maxlen + 120
        delta_rows = []
        min_seq = 0
        for chunk_start in range(0, total, 97):
            _feed_specific_events(min(97, total - chunk_start), start=chunk_start)
            _assert(not guard.events("update_specific_event_table"), "a new event must not resend the whole table")
            lc._flush_specific_event_delta()
        for payload in guard.events("specific_event_delta"):
            delta_rows.extend(payload["rows"])
            min_seq = payload["min_seq"]
        kept_delta_rows = [row for row in delta_rows if row["seq"] >= min_seq]

        guard.emitted.clear()
        lc._apply_specific_filter_and_emit()
        full_rows = guard.events("update_specific_event_table")[-1]
        _assert_equal(len(full_rows), lc.event_log_cache.maxlen, "full rebuild row count changed")
        _assert_equal(kept_delta_rows, full_rows, "delta rows differ from the full rebuild rows")
        _assert_equal(lc.specific_event_results, full_rows, "incremental server table differs from a rebuild")
        _assert_equal(min_seq, lc.event_log_cache[0]["seq"], "delta must report the oldest cached row")
        raw_by_seq = {item["seq"]: item["log"] for item in lc.event_log_cache}
        _assert(all(row["raw_log"] == raw_by_seq[row["seq"]] for row in full_rows), "raw log must stay byte-identical")
        _assert(all("json-" in row["details"] or "<" in row["details"] for row in full_rows), "formatted JSON column missing")


def test_specific_validator_filters_clear_and_snapshot() -> None:
    with _SpecificStateGuard() as guard:
        lc.specific_event_name_filters = ["ad_"]
        _feed_specific_events(30)
        _assert(all(row["event_name"].startswith("ad_") for row in lc.specific_event_pending), "name filter not applied to new rows")
        lc.specific_event_name_filters = ["session_"]
        lc._apply_specific_filter_and_emit()
        _assert_equal(lc.specific_event_pending, [], "a full rebuild must absorb pending rows")
        full = guard.events("update_specific_event_table")[-1]
        _assert(full and all(row["event_name"].startswith("session_") for row in full), "filter change did not rebuild")
        _assert_equal(lc._flush_specific_event_delta(), 0, "rows inside the rebuild were sent again")

        guard.emitted.clear()
        with lc.app.test_request_context("/"):
            lc.request.sid = "harness-sid"
            lc.refresh()
        snapshot = [(payload, to) for event, payload, to in guard.emitted if event == "update_specific_event_table"]
        _assert(snapshot and snapshot[-1][1] == "harness-sid", "refresh must send the current table to that client")
        _assert_equal(snapshot[-1][0], lc.specific_event_results, "refresh snapshot differs from the server table")

        _feed_specific_events(5, start=100)
        lc.cl() if hasattr(lc, "cl") else None
        _assert_equal((lc.specific_event_pending, list(lc.event_log_cache)), ([], []), "Clear must drop pending rows")


def test_specific_validator_delta_ui_contract() -> None:
    html = lc.app.test_client().get("/").get_data(as_text=True)
    for needle in (
        "function createLiveTable(opts)",
        "tbody.innerHTML = filtered.map(opts.rowHtml).join('');",
        "tbody.insertAdjacentHTML('beforeend', appendRows.map(opts.rowHtml).join(''));",
        "var LIVE_TABLE_LARGE_INTERVAL_MS = 1000;",
        "function specificRowHtml(res)",
        "socket.on('specific_event_delta', (payload) => specificLive.applyDelta(payload));",
        "if (tabName === 'Specific' && specificLive) specificLive.onTabShown();",
    ):
        _assert(needle in html, f"Specific Validator delta UI contract missing: {needle}")
    row_template = html.split("function specificRowHtml(res) {", 1)[1].split("`;", 1)[0]
    for column in ('class="py-2 px-3 details-cell text-sm">${res.details}</td>',
                   "${escapeHTML(res.raw_log || '')}",
                   "data-json='${escapeAttribute(res.json_data)}'>View JSON</button>"):
        _assert(column in row_template, f"Specific row template lost a column: {column}")


class _ValidatorStateGuard:
    NAMES = ("validator_pending", "validator_seq", "validator_active", "is_paused", "active_platform",
             "default_params", "required_params")

    def __enter__(self):
        self.values = {name: getattr(lc, name) for name in self.NAMES}
        self.rows = list(lc.validator_results)
        self.dedup_seen = set(lc.record_dedup_seen["validator"])
        self.dedup_order = list(lc.record_dedup_order["validator"])
        self.emit = lc.socketio.emit
        self.emitted = []
        lc.socketio.emit = lambda event, payload=None, **kw: self.emitted.append((event, payload, kw.get("to")))
        lc.validator_results.clear()
        lc._clear_record_dedup("validator")
        lc.validator_pending = []
        lc.validator_active = True
        lc.is_paused = False
        lc.active_platform = "android"
        return self

    def __exit__(self, *exc):
        lc.socketio.emit = self.emit
        for name, value in self.values.items():
            setattr(lc, name, value)
        lc.validator_results.clear()
        lc.validator_results.extend(self.rows)
        lc.record_dedup_seen["validator"].clear()
        lc.record_dedup_seen["validator"].update(self.dedup_seen)
        lc.record_dedup_order["validator"].clear()
        lc.record_dedup_order["validator"].extend(self.dedup_order)
        return False

    def events(self, name):
        return [payload for event, payload, _to in self.emitted if event == name]


def test_validator_delta_matches_server_table() -> None:
    """Validator rows reach the UI once, unchanged, in order; old rows are reported by min_seq."""
    with _ValidatorStateGuard() as guard:
        lc.default_params = ["param_0", "missing_param"]
        total = lc.validator_results.maxlen + 150
        sent = []
        min_seq = 0
        params = {f"param_{k}": f"value_{k}" for k in range(8)}
        for index in range(total):
            line = (
                f"Oct 20 16:43:{index % 60:02d} iPhone-12 TrainIdle(UnityFramework)[5706] <Notice>: [Tracking] "
                "TrackingService->Track: " + json.dumps({"EventName": "session_start_customs", "params": dict(params, seq=index)})
            )
            event_name, event_params, json_string = lc.find_and_parse_event(line)
            lc.process_event_validator_log(event_name, event_params, json_string, line, "ios-device")
            if index % 113 == 0:
                lc._flush_validator_delta()
        lc._flush_validator_delta()
        _assert(not guard.events("update_validator_table"), "a new event must not resend the whole Validator table")
        for payload in guard.events("validator_delta"):
            sent.extend(payload["rows"])
            min_seq = payload["min_seq"]
        kept = [row for row in sent if row["seq"] >= min_seq]
        _assert_equal(kept, list(lc.validator_results), "Validator deltas differ from the server table")
        _assert_equal(min_seq, lc.validator_results[0]["seq"], "delta must report the oldest kept row")
        _assert(all("Missing" in row["details"] and row["status"] == "FAILED" for row in kept), "validation result changed")
        _assert(all(row["raw_log"].startswith("Oct 20 16:43:") for row in kept), "raw log column changed")

        guard.emitted.clear()
        with lc.app.test_request_context("/"):
            lc.request.sid = "harness-sid"
            lc.refresh()
        snapshot = [(payload, to) for event, payload, to in guard.emitted if event == "update_validator_table"]
        _assert(snapshot and snapshot[-1][1] == "harness-sid", "refresh must send the Validator table to that client")
        _assert_equal(snapshot[-1][0], list(lc.validator_results), "refresh snapshot differs from the server table")

        lc.validator_pending.append({"seq": -1})
        lc.cl()
        _assert_equal((lc.validator_pending, list(lc.validator_results)), ([], []), "Clear must drop pending Validator rows")


def test_validator_delta_ui_contract() -> None:
    html = lc.app.test_client().get("/").get_data(as_text=True)
    for needle in (
        "function validatorRowHtml(res)",
        "function renderValidatorTable(results) {",
        "validatorLive.renderFull(results);",
        "if (validatorLive.applyDelta(payload)) updateDefaultEventStatus(validator_results_cache);",
        "validatorLive.setAll(validator_results_cache);",
        "if (tabName === 'Validator' && validatorLive) validatorLive.onTabShown();",
        "if (el.textContent !== text) el.textContent = text;",
        "function removeLeadingRows(tbody, count) {",
    ):
        _assert(needle in html, f"Validator delta UI contract missing: {needle}")
    row_template = html.split("function validatorRowHtml(res) {", 1)[1].split("`;", 1)[0]
    for column in ("${res.details}", "${escapeHTML(res.raw_log || '')}", "View JSON"):
        _assert(column in row_template, f"Validator row template lost a column: {column}")


class _LiveTablesGuard:
    """Snapshot/restore the Revenue and live-table globals; capture emits."""

    def __enter__(self):
        self.tables = {name: list(rows) for name, rows in lc.LIVE_TABLE_ROWS.items()}
        self.adrevenue = list(lc.adrevenue_logs)
        self.values = {name: getattr(lc, name) for name in (
            "adrevenue_rendered", "adrevenue_pending", "adrevenue_seq", "live_table_seq",
            "adrevenue_default_params", "adrevenue_source_params", "active_platform", "is_paused")}
        self.pending = {name: list(rows) for name, rows in lc.LIVE_TABLE_PENDING.items()}
        self.dedup = {name: (set(lc.record_dedup_seen[name]), list(lc.record_dedup_order[name])) for name in ("adrevenue",)}
        self.emit = lc.socketio.emit
        self.emitted = []
        lc.socketio.emit = lambda event, payload=None, **kw: self.emitted.append((event, payload, kw.get("to")))
        for rows in lc.LIVE_TABLE_ROWS.values():
            rows.clear()
        lc.adrevenue_logs.clear()
        lc.adrevenue_rendered = []
        lc.adrevenue_pending = []
        lc._clear_live_table_pending()
        lc._clear_record_dedup("adrevenue")
        lc.active_platform = "android"
        lc.is_paused = False
        return self

    def __exit__(self, *exc):
        lc.socketio.emit = self.emit
        for name, rows in self.tables.items():
            lc.LIVE_TABLE_ROWS[name].clear()
            lc.LIVE_TABLE_ROWS[name].extend(rows)
        lc.adrevenue_logs.clear()
        lc.adrevenue_logs.extend(self.adrevenue)
        for name, value in self.values.items():
            setattr(lc, name, value)
        for name, rows in self.pending.items():
            lc.LIVE_TABLE_PENDING[name] = rows
        for name, (seen, order) in self.dedup.items():
            lc.record_dedup_seen[name].clear()
            lc.record_dedup_seen[name].update(seen)
            lc.record_dedup_order[name].clear()
            lc.record_dedup_order[name].extend(order)
        return False

    def events(self, name):
        return [payload for event, payload, _to in self.emitted if event == name]


def test_revenue_delta_matches_full_rebuild() -> None:
    """Revenue rows built one at a time equal a full rebuild, row for row."""
    with _LiveTablesGuard() as guard:
        lc.adrevenue_default_params = ["adRevenue", "currency", "missing_param"]
        lc.adrevenue_source_params = {"appsflyer": ["custom_parameters"]}
        total = lc.adrevenue_logs.maxlen + 75
        for index in range(total):
            kind = index % 4
            raw = f"Oct 21 09:00:{index % 60:02d} iPhone-12 TrainIdle[5706] <Notice>: revenue row {index}"
            if kind == 0:
                lc._record_adrevenue_log("ios-device", "appmetrica", "ad_revenue",
                                         {"adRevenue": index, "currency": "USD", "payload": {"x": index}}, raw)
            elif kind == 1:
                lc._record_adrevenue_log("ios-device", "appsflyer", "af_ad_revenue",
                                         {"ad_network": {"payload": {"custom_parameters": {"k": index}}}}, raw)
            elif kind == 2:
                lc._record_adrevenue_log("ios-device", "adjust", "Adjust adrevenue", {"revenue": index}, raw,
                                         json.dumps({"revenue": index}), "response", skip_validation=True)
            else:
                lc._record_adrevenue_log("ios-device", "adjust", "Adjust Config",
                                         {"IsSendingInBackgroundEnabled": True, "IsCostDataInAttributionEnabled": index % 8 == 3,
                                          "IsAdServicesEnabled": True, "IsIdfaReadingEnabled": True}, raw, skip_validation=True)
            if index % 211 == 0:
                lc._flush_adrevenue_delta()
        lc._flush_adrevenue_delta()
        _assert(not guard.events("update_adrevenue_table"), "a new Revenue row must not resend the whole table")
        sent = [row for payload in guard.events("adrevenue_delta") for row in payload["rows"]]
        min_seq = guard.events("adrevenue_delta")[-1]["min_seq"]
        kept = [row for row in sent if row["seq"] >= min_seq]
        guard.emitted.clear()
        lc._apply_adrevenue_filter_and_emit()
        full = guard.events("update_adrevenue_table")[-1]
        _assert_equal(len(full), lc.adrevenue_logs.maxlen, "Revenue rebuild row count changed")
        _assert_equal(kept, full, "Revenue delta rows differ from a full rebuild")
        _assert_equal(lc.adrevenue_rendered, full, "server Revenue table differs from a full rebuild")
        _assert_equal({row["status"] for row in full}, {"PASSED", "FAILED", "INFO"}, "Revenue statuses not exercised")


def test_live_tables_delta_snapshot_and_clear() -> None:
    """Load Ads, Load Ads Ext, Callback and Price Rotation send new rows only, unchanged and in order."""
    with _LiveTablesGuard() as guard:
        for name, rows in lc.LIVE_TABLE_ROWS.items():
            total = rows.maxlen + 40
            for index in range(total):
                lc._live_table_append(name, {"device_id": "dev", "device_name": "Dev", "raw_log": f"{name} raw {index}",
                                             "type": "Ad Event", "event_name": "onAdLoadFailed", "ad_format": "interstitial"})
                if index % 157 == 0:
                    lc._flush_live_table(name)
            lc._flush_live_table(name)
            deltas = guard.events(lc.LIVE_TABLE_DELTA_EVENTS[name])
            sent = [row for payload in deltas for row in payload["rows"]]
            kept = [row for row in sent if row["seq"] >= deltas[-1]["min_seq"]]
            _assert_equal(kept, list(rows), f"{name} deltas differ from the server table")
            _assert_equal(len(sent), total, f"{name} lost or repeated a row")
        _assert(not any(event.startswith("update_") for event, _p, _t in guard.emitted), "a new row must not resend a whole table")

        guard.emitted.clear()
        with lc.app.test_request_context("/"):
            lc.request.sid = "harness-sid"
            lc.refresh()
        snapshots = {event: (payload, to) for event, payload, to in guard.emitted
                     if event in ("update_load_ads", "update_load_ads_ext", "update_callback_ad_table",
                                  "update_price_rotation_table", "update_adrevenue_table") and to == "harness-sid"}
        _assert_equal(len(snapshots), 5, "refresh must send every live table to that client")
        _assert_equal(snapshots["update_callback_ad_table"][0], list(lc.callback_ad_logs), "callback snapshot differs")

        lc._live_table_append("callback", {"device_id": "dev", "raw_log": "pending row"})
        lc.cl()
        _assert(not any(lc.LIVE_TABLE_PENDING.values()), "Clear must drop pending live-table rows")


def test_live_tables_ui_contract() -> None:
    html = lc.app.test_client().get("/").get_data(as_text=True)
    for needle in (
        "var adRevenueLive = createLiveTable({",
        "var callbackLive = createLiveTable({",
        "var priceRotationLive = createLiveTable({",
        "var loadAdsLive = simpleTableLive('loadAdsTableBody', 'tabContentLoadAds'",
        "var loadAdsExtLive = simpleTableLive('loadAdsExtTableBody', 'tabContentLoadAdsExt'",
        "socket.on('adrevenue_delta', (payload) => adRevenueLive.applyDelta(payload));",
        "socket.on('callback_ad_delta', (payload) => callbackLive.applyDelta(payload));",
        "socket.on('price_rotation_delta', (payload) => priceRotationLive.applyDelta(payload));",
        "socket.on('load_ads_delta', (payload) => loadAdsLive.applyDelta(payload));",
        "socket.on('load_ads_ext_delta', (payload) => loadAdsExtLive.applyDelta(payload));",
        "if (tabName === 'AdRevenue' && adRevenueLive) adRevenueLive.onTabShown();",
        "if (tabName === 'LoadAdsExt' && loadAdsExtLive) loadAdsExtLive.onTabShown();",
        "const visible = opts.makeFilter ? opts.makeFilter() : opts.visible;",
    ):
        _assert(needle in html, f"live-table UI contract missing: {needle}")
    for fn, columns in (
        ("function adRevenueRowHtml(res) {", ("${res.details}", "escapeHTML(res.raw_log", "View JSON")),
        ("function callbackRowHtml(res) {", ("escapeHTML(res.raw_log", "View JSON")),
        ("function priceRotationRowHtml(res) {", ("escapeHTML(res.details || '')", "escapeHTML(res.raw_log || '')")),
    ):
        template = html.split(fn, 1)[1].split("\n        }", 1)[0]
        for column in columns:
            _assert(column in template, f"{fn} lost a column: {column}")


def test_repository_moved_to_indiezvn() -> None:
    """Update, payload and preset URLs use the company repo first and keep trucbm as fallback."""
    import remote_update as updater
    import importlib.util as _ilu
    spec = _ilu.spec_from_file_location("sync_update_manifest", ROOT / "tools" / "sync_update_manifest.py")
    sync = _ilu.module_from_spec(spec)
    spec.loader.exec_module(sync)
    config = json.loads((ROOT / "remote_update_config_v250.json").read_text(encoding="utf-8"))
    services = (ROOT / "services_checker" / "app.py").read_text(encoding="utf-8", errors="ignore")
    groups = {
        "remote_update.DEFAULT_MANIFEST_URLS": list(updater.DEFAULT_MANIFEST_URLS),
        "remote_update.DEFAULT_FILE_URL_BASES": list(updater.DEFAULT_FILE_URL_BASES),
        "remote_update_config_v250.json": [config["manifest_url"]] + list(config["manifest_urls"]),
        "Log_checker.DEFAULT_REMOTE_MANIFEST_URLS": [lc.DEFAULT_REMOTE_MANIFEST_URL] + list(lc.DEFAULT_REMOTE_MANIFEST_URLS),
        "Log_checker.SDK_CHECK_PRESETS_REMOTE_URLS": list(lc.SDK_CHECK_PRESETS_REMOTE_URLS),
        "Log_checker.PACKAGE_LOG_PRESETS_REMOTE_URLS": list(lc.PACKAGE_LOG_PRESETS_REMOTE_URLS),
        "sync_update_manifest.PAYLOAD_URL_BASES": list(sync.PAYLOAD_URL_BASES),
    }
    for name, urls in groups.items():
        _assert("/indiezvn/Eventchecker" in urls[0], f"{name} must try the indiezvn repo first: {urls[0]}")
        owners = ["indiezvn" if "/indiezvn/" in u else "trucbm" if "/trucbm/" in u else "?" for u in urls]
        _assert("?" not in owners, f"{name} has an unknown repository: {urls}")
        _assert("trucbm" in owners, f"{name} must keep a trucbm fallback")
        first_old = owners.index("trucbm")
        github_new = [u for u in urls if "/indiezvn/" in u and "jsdelivr" not in u]
        _assert(all(urls.index(u) < first_old for u in github_new), f"{name}: every GitHub indiezvn URL must come before trucbm")
    _assert('SERVICES_CHECKER_GITHUB_REPO = "indiezvn/Eventchecker"' in services, "Services Checker presets must read the indiezvn repo")
    for doc in ("README_SETUP_TEAM.md", "README_SETUP_MAC.md", "README_SETUP_WINDOWS.md", "CODEX_SETUP_CHECKLIST.md"):
        _assert("github.com/trucbm/Eventchecker" not in (ROOT / doc).read_text(encoding="utf-8"), f"{doc} still clones the old repository")

    # If the company repo cannot be reached, the next (trucbm) URL is used.
    calls = []
    original_download = updater._download
    original_delays = updater.DOWNLOAD_RETRY_DELAYS
    try:
        def fake_download(url, timeout):
            calls.append(url)
            if "/indiezvn/" in url:
                raise OSError("indiezvn unreachable")
            return b'{"version": "ok"}'
        updater._download = fake_download
        updater.DOWNLOAD_RETRY_DELAYS = (0, 0)
        data, used = updater._download_first(updater.DEFAULT_MANIFEST_URLS, 5)
        _assert("/trucbm/" in used and data, f"updater did not fall back to trucbm: {used}")
        _assert("/indiezvn/" in calls[0], "updater must try indiezvn first")
    finally:
        updater._download = original_download
        updater.DOWNLOAD_RETRY_DELAYS = original_delays


def test_sdk_check_results_text_size() -> None:
    """SDK Check results use the same small text as the other result tables."""
    text = (ROOT / "Log_checker.py").read_text(encoding="utf-8", errors="ignore")
    _assert('<pre class="font-mono ${sizeClass} leading-5" style="margin: 0; white-space: pre-wrap;">' in text, "SDK Check rows must have an explicit small text size")
    _assert("const sizeClass = res.status === 'LABEL' ? 'text-sm' : 'text-xs';" in text, "SDK Check label/row sizes changed")
    _assert('<pre style="font-family: monospace; margin: 0;' not in text, "unsized monospace <pre> is back in SDK Check")


def test_full_window_layout() -> None:
    """The app shell spans the whole window and the visible tab fills the height below the tab bar."""
    text = (ROOT / "Log_checker.py").read_text(encoding="utf-8", errors="ignore")
    _assert('<div class="container mx-auto' not in text, "the width-capped container is back")
    _assert('<div id="appShell" class="w-full max-w-none p-3 sm:p-4 lg:p-6 h-full flex flex-col">' in text, "app shell must be full width")
    _assert('<div id="tabScrollArea" class="flex-grow overflow-auto">' in text, "tab area id missing")
    _assert('#tabScrollArea > [id^="tabContent"]:not(.hidden) { flex: 1 0 auto; display: flex; flex-direction: column; }' in text, "visible tab must fill the height")
    _assert('#tabScrollArea > [id^="tabContent"]:not(.hidden) > div:last-child { flex: 1 0 auto; }' in text, "last card of the visible tab must stretch")


def test_indiez_logo_footer() -> None:
    """The INDIEZ logo sits in the footer, embedded as a PNG data URI so the update payload carries it."""
    _assert(lc.INDIEZ_LOGO_DATA_URI.startswith("data:image/png;base64,iVBORw0KGgo"), "footer logo must be an embedded PNG")
    html = lc.app.test_client().get("/").get_data(as_text=True)
    _assert('<div id="appFooter" class="relative flex-shrink-0 flex items-center justify-center pt-2">' in html, "footer missing")
    _assert('id="toggleThemeBtn" type="button" role="switch"' in html, "the Dark mode switch must sit in the footer")
    _assert(f'<img src="{lc.INDIEZ_LOGO_DATA_URI}" alt="INDIEZ"' in html, "footer must render the INDIEZ logo")


def test_performance_monitor_parsers() -> None:
    """Performance tab: SurfaceFlinger layer pick, frame timing, FPS/jank, meminfo and /proc RSS parsing."""
    listing = "\n".join([
        "RequestedLayerState{b40a98b ActivityRecordInputSink com.game/com.unity3d.player.UnityPlayerActivity#669 parentId=663 z=-2147483648}",
        "RequestedLayerState{Background for SurfaceView[com.game/com.unity3d.player.UnityPlayerActivity]@0#677 parentId=675 z=-2147483648}",
        "RequestedLayerState{SurfaceView[com.game/com.unity3d.player.UnityPlayerActivity]@0#675 parentId=674 relativeParentId=671 z=-2}",
        "RequestedLayerState{SurfaceView[com.game/com.unity3d.player.UnityPlayerActivity]@0(BLAST)#676 parentId=675}",
        "RequestedLayerState{c7591c com.game/com.unity3d.player.UnityPlayerActivity#670 parentId=663}",
        "SurfaceView - com.other/x.Main#0",
    ])
    candidates = lc._perf_layer_candidates(listing, "com.game")
    _assert_equal(candidates[0], "SurfaceView[com.game/com.unity3d.player.UnityPlayerActivity]@0(BLAST)#676", "the game's BLAST SurfaceView comes first")
    _assert(all("Background for" not in c and "InputSink" not in c for c in candidates), "helper layers must be skipped")
    _assert_equal(lc._perf_layer_candidates("SurfaceView - com.game/com.unity3d.player.UnityPlayerActivity#0", "com.game"),
                  ["SurfaceView - com.game/com.unity3d.player.UnityPlayerActivity#0"], "old --list format must work")
    restarted = "\n".join([
        "RequestedLayerState{49005ce Splash Screen com.game#1155}",
        "RequestedLayerState{SurfaceView[com.game/com.unity3d.player.UnityPlayerActivity]@0(BLAST)#735 parentId=7}",
        "RequestedLayerState{SurfaceView[com.game/com.unity3d.player.UnityPlayerActivity]@0(BLAST)#1170 parentId=1169}",
    ])
    _assert_equal(lc._perf_layer_candidates(restarted, "com.game")[0], "SurfaceView[com.game/com.unity3d.player.UnityPlayerActivity]@0(BLAST)#1170",
                  "after an ad or a restart the newest game SurfaceView wins over stale ones and the splash window")
    source = (ROOT / "Log_checker.py").read_text(encoding="utf-8")
    _assert("# A layer that never draws (a splash window, a closed activity) must be replaced." in source and
            "upgrade = layer and not layer.startswith(\"SurfaceView\")" in source, "a splash/stale layer is re-resolved")
    _assert("game_not_drawing" in source, "0 FPS explains that the game is not drawing")
    latency = "16666666\n0\t0\t0\n100\t1000\t90\n200\t2000\t190\n300\t9223372036854775807\t290\n"
    _assert_equal(lc._perf_parse_latency(latency), (16666666, [300, 1000, 2000]), "pending frames fall back to the desired time")
    frames = [i * 16_666_667 for i in range(1, 61)]
    _assert_equal(lc._perf_frame_stats(frames, 0, 1.0)[0], 60.0, "60 frames in 1 s is 60 FPS")
    slow = frames[:30] + [frames[29] + 66_000_000 + i * 16_666_667 for i in range(26)]
    fps, frame_max_ms, jank = lc._perf_frame_stats(slow, 0, 1.0)
    _assert_equal((fps, frame_max_ms, jank), (56.0, 66.0, 1), "a 66 ms frame is one jank")
    meminfo = """ App Summary
                       Pss(KB)                        Rss(KB)
           Java Heap:    77952                          98504
         Native Heap:    90608                          92720
                Code:   253440                         460628
            Graphics:   160479                         160479
           TOTAL PSS:   922574            TOTAL RSS:  1126803       TOTAL SWAP PSS:      145
"""
    memory = lc._perf_parse_meminfo(meminfo)
    _assert_equal((memory["total_pss"], memory["java"], memory["native"], memory["graphics"]), (901.0, 76.1, 88.5, 156.7), "meminfo App Summary in MB")
    _assert_equal(lc._perf_parse_meminfo("no summary"), {}, "missing summary gives no memory")
    older = """        TOTAL   955314   820752    95092       59   287982
 App Summary
           Java Heap:    64984
         Native Heap:   192768
            Graphics:   146680
               TOTAL:   955314       TOTAL SWAP PSS:       59
"""
    memory = lc._perf_parse_meminfo(older)
    _assert_equal((memory["total_pss"], memory["graphics"]), (932.9, 143.2), "Android 11 'TOTAL:' summary is the PSS total")
    _assert_equal(lc._perf_parse_proc_status_rss("Name:\tgame\nVmRSS:\t 1109504 kB\n"), 1083.5, "VmRSS in MB")
    _assert(lc.PERF_MEMINFO_EVERY_SAMPLES >= 10, "dumpsys meminfo stalls the game; it must stay infrequent")
    html = lc.app.test_client().get("/").get_data(as_text=True)
    for needle in ('id="tabBtnPerformance"', 'id="tabContentPerformance"', 'id="perfFpsChart"', 'id="perfMemChart"',
                   "'tabContentServicesChecker', 'tabContentPerformance', 'tabContentPackage'",
                   "if (tabName === 'Performance') perfOnTabShown();"):
        _assert(needle in html, f"Performance tab is missing {needle}")
    client = lc.app.test_client()
    _assert_equal(client.post("/api/perf/start", json={"device": "X", "package": "bad package"}).status_code, 400, "package is validated")
    status = client.get("/api/perf/status").get_json()
    _assert(status["ok"] and not status["running"], "status endpoint works when idle")


def test_performance_low_fps_capture() -> None:
    """Low-FPS screenshots: first drop captures, then once per cooldown; PNGs land in the session folder."""
    should = lc._perf_should_capture
    cooldown = lc.PERF_CAPTURE_COOLDOWN_SECONDS
    _assert(should(38, 40, False, 0, 0), "the first drop to the threshold captures")
    _assert(should(40, 40, False, 0, 0), "FPS equal to the threshold captures")
    _assert(not should(41, 40, False, 99, 0), "above the threshold never captures")
    _assert(not should(30, 40, True, cooldown - 1, 1), "a sustained drop waits for the cooldown")
    _assert(should(30, 40, True, cooldown, 1), "a sustained drop captures again after the cooldown")
    _assert(not should(30, 0, False, 99, 0), "threshold 0 means off")
    _assert(not should(0, 40, False, 99, 0), "0 FPS (game in background) is not captured")
    _assert(not should(30, 40, False, 99, lc.PERF_MAX_CAPTURES), "captures are capped per session")
    _assert_equal((lc._perf_clean_threshold("40"), lc._perf_clean_threshold(None), lc._perf_clean_threshold(-1), lc._perf_clean_threshold("x")),
                  (40, 0, None, None), "threshold validation")
    png = b"\x89PNG\r\n\x1a\nfake"
    original_run = lc.subprocess.run
    with tempfile.TemporaryDirectory() as temp_dir:
        folder = os.path.join(temp_dir, "com.game_20261028_100000")
        try:
            lc.subprocess.run = lambda *a, **k: types.SimpleNamespace(stdout=png, returncode=0)
            with lc.perf_lock:
                lc.perf_state.update({"session": 999, "captures": [], "capture_busy": True})
            lc._perf_capture_screen(999, "SERIAL", folder, 75.4, 31.6)
            with open(os.path.join(folder, "01m15s_fps32.png"), "rb") as handle:
                _assert_equal(handle.read(), png, "screenshot saved as <time>_fps<N>.png")
            _assert_equal(lc.perf_state["captures"], [{"t": 75.4, "fps": 31.6, "file": "01m15s_fps32.png"}], "capture recorded")
            _assert(not lc.perf_state["capture_busy"], "capture slot released")
            lc.subprocess.run = lambda *a, **k: types.SimpleNamespace(stdout=b"error: device offline", returncode=1)
            lc.perf_state["capture_busy"] = True
            lc._perf_capture_screen(999, "SERIAL", folder, 80.0, 20.0)
            _assert_equal(len(lc.perf_state["captures"]), 1, "a failed screencap is not recorded")
            _assert(not lc.perf_state["capture_busy"], "a failed screencap still releases the slot")
        finally:
            lc.subprocess.run = original_run
            with lc.perf_lock:
                lc.perf_state.update({"session": 0, "captures": [], "capture_busy": False})
    html = lc.app.test_client().get("/").get_data(as_text=True)
    for needle in ('id="perfCaptureToggle"', 'id="perfCaptureThreshold"', 'id="perfOpenCapturesBtn"', "fetch('/api/perf/open-captures'"):
        _assert(needle in html, f"capture UI is missing {needle}")
    _assert_equal(lc.app.test_client().post("/api/perf/capture-threshold", json={"threshold": 500}).status_code, 400, "threshold over 240 is rejected")

def test_performance_android_prebuffer() -> None:
    """Android low-FPS capture saves a prebuffered raw frame from inside the measured second, as PNG."""
    import gzip as _gzip
    import struct as _struct
    import zlib as _zlib
    raw = _struct.pack("<IIII", 2, 1, 1, 0) + bytes([255, 0, 0, 255, 0, 0, 255, 255])
    png = lc._perf_raw_to_png(raw)
    _assert(png and png.startswith(b"\x89PNG\r\n\x1a\n"), "raw RGBA frame becomes a PNG")
    idat = png[png.index(b"IDAT") + 4:png.index(b"IEND") - 8]
    _assert_equal(list(_zlib.decompress(idat)), [0, 255, 0, 0, 0, 0, 255], "pixels kept as RGB rows")
    bgra = _struct.pack("<III", 1, 1, 5) + bytes([10, 20, 30, 255])
    idat = lc._perf_raw_to_png(bgra)
    _assert(idat is not None, "12-byte header and BGRA are supported")
    _assert_equal(lc._perf_raw_to_png(b"short"), None, "a truncated frame is rejected")
    frames = [(10.0, b"a"), (10.6, b"b"), (11.4, b"c")]
    _assert_equal(lc._perf_pick_frame(frames, 10.2, 11.2), (10.6, b"b"), "frame closest to the window middle")
    _assert_equal(lc._perf_pick_frame(frames, 11.8, 12.8), (11.4, b"c"), "a frame just before the window beats a late fresh shot")
    _assert_equal(lc._perf_pick_frame(frames, 13.0, 14.0), None, "no frame near the window")
    _assert_equal(lc._perf_pick_frame(frames, 10.2, 11.2, 11.3), (11.4, b"c"), "the frame nearest the hitch wins over the window middle")
    presents = [1_000_000_000, 1_016_000_000, 1_032_000_000, 1_200_000_000, 1_216_000_000]
    _assert_equal(lc._perf_slowest_gap_end(presents[1:], presents[0]), 1_200_000_000, "hitch = first frame after the longest gap")
    _assert_equal(lc._perf_slowest_gap_end([], 0), 0, "no frames, no hitch")
    _assert_equal(lc._perf_capture_filename(77.6, 32.8, 169.3), "01m17s_fps33_slow169ms.png", "file names the slowest frame")
    source = (ROOT / "Log_checker.py").read_text(encoding="utf-8")
    _assert("if fps is not None and not probe_window:" in source, "a second slowed by our own meminfo read is never captured")
    _assert("perf.samples.filter(s => s.fps > 0 && !s.probe)" in source, "meminfo seconds stay out of Avg / Low")

    original_run, original_wait = lc.subprocess.run, lc.PERF_ANDROID_FRAME_WAIT_SECONDS
    calls = []
    with tempfile.TemporaryDirectory() as temp_dir:
        folder = os.path.join(temp_dir, "com.game_20261028_100000")
        try:
            lc.PERF_ANDROID_FRAME_WAIT_SECONDS = 0
            lc.subprocess.run = lambda *a, **k: calls.append(a) or types.SimpleNamespace(stdout=b"\x89PNG\r\n\x1a\nfresh", returncode=0)
            with lc.perf_lock:
                lc.perf_state.update({"session": 998, "captures": [], "capture_busy": True})
                lc.perf_state["frames"].clear()
                lc.perf_state["frames"].append((50.5, _gzip.compress(raw)))  # as `screencap | gzip -1` sends it
            lc._perf_capture_screen(998, "SERIAL", folder, 61.0, 30.0, (50.0, 51.0, 50.3))
            with open(os.path.join(folder, "01m01s_fps30.png"), "rb") as handle:
                _assert_equal(handle.read(), png, "the gzipped prebuffered frame from the drop is saved as PNG")
            _assert_equal(lc.perf_state["captures"][-1].get("offset"), 0.2, "capture records how far it is from the hitch")
            _assert_equal(calls, [], "no extra screencap when a buffered frame exists")
            lc._perf_capture_screen(998, "SERIAL", folder, 70.0, 30.0, (60.0, 61.0))
            with open(os.path.join(folder, "01m10s_fps30.png"), "rb") as handle:
                _assert(handle.read().endswith(b"fresh"), "no frame in the window falls back to a fresh screencap")
            _assert_equal(len(lc.perf_state["captures"]), 2, "both captures recorded")
        finally:
            lc.subprocess.run = original_run
            lc.PERF_ANDROID_FRAME_WAIT_SECONDS = original_wait
            with lc.perf_lock:
                lc.perf_state.update({"session": 0, "captures": [], "capture_busy": False})
                lc.perf_state["frames"].clear()

def test_performance_clear_captures() -> None:
    """Clear captures deletes every session folder of one project only, and never while it is recording."""
    original_root = lc._perf_captures_root
    client = lc.app.test_client()
    with tempfile.TemporaryDirectory() as temp_dir:
        def make(name, files=2):
            folder = os.path.join(temp_dir, name)
            os.makedirs(folder)
            for i in range(files):
                with open(os.path.join(folder, f"00m0{i}s_fps30.png"), "wb") as handle:
                    handle.write(b"\x89PNG" + b"0" * 100)
            return folder
        try:
            lc._perf_captures_root = lambda: temp_dir
            mine = [make("com.game_20261028_100000"), make("com.game_20261028_110000", 1)]
            others = [make("com.game2_20261028_100000"), make("com.game_extra_20261028_100000"), make("Con_Cung_20261028_100000")]
            summary = client.get("/api/perf/captures-summary?package=com.game").get_json()
            _assert_equal((summary["folders"], summary["files"], summary["bytes"]), (2, 3, 312), "summary counts only this project")
            _assert_equal(client.get("/api/perf/captures-summary?package=../etc").status_code, 400, "project name is validated")
            with lc.perf_lock:
                lc.perf_state.update({"running": True, "package": "com.game", "capture_dir": mine[0], "captures": [{"t": 1}]})
            _assert_equal(client.post("/api/perf/clear-captures", json={"package": "com.game"}).status_code, 409, "not while recording it")
            _assert(all(os.path.isdir(f) for f in mine), "nothing deleted while recording")
            with lc.perf_lock:
                lc.perf_state["running"] = False
            cleared = client.post("/api/perf/clear-captures", json={"package": "com.game"}).get_json()
            _assert_equal((cleared["ok"], cleared["files"]), (True, 3), "clear reports what it deleted")
            _assert(not any(os.path.exists(f) for f in mine), "all sessions of the project are gone")
            _assert(all(os.path.isdir(f) for f in others), "other projects (and look-alike names) are kept")
            _assert_equal(lc.perf_state["captures"], [], "markers of the cleared session are dropped")
            cleared = client.post("/api/perf/clear-captures", json={"package": "Con Cung"}).get_json()
            _assert_equal(cleared["files"], 2, "iOS bundle names with spaces map to their folders")
        finally:
            lc._perf_captures_root = original_root
            with lc.perf_lock:
                lc.perf_state.update({"running": False, "package": "", "capture_dir": "", "captures": []})
    html = client.get("/").get_data(as_text=True)
    for needle in ('id="perfClearCapturesBtn"', "fetch('/api/perf/clear-captures'", "confirm(`Delete ${summary.files} screenshots"):
        _assert(needle in html, f"clear captures UI is missing {needle}")

def test_performance_recorded_sessions() -> None:
    """Each session is saved as a JSON file (autosave + final save on Stop) and can be listed, loaded and deleted."""
    original_root = lc._perf_sessions_root
    client = lc.app.test_client()
    with tempfile.TemporaryDirectory() as temp_dir:
        try:
            lc._perf_sessions_root = lambda: temp_dir
            samples = [
                {"t": 1.0, "fps": 60.0, "jank": 1, "mem": {"total_pss": 900.0}},
                {"t": 2.0, "fps": 30.0, "jank": 9, "probe": True},
                {"t": 3.0, "fps": 50.0, "jank": 2, "rss": 1000.0},
                {"t": 4.0, "fps": 0.0, "jank": 0, "mem": {"total_pss": 950.0}},
            ]
            with lc.perf_lock:
                lc.perf_state.update({"session": 997, "running": True, "record_id": "com.game_20261028_150000", "package": "com.game",
                                      "platform": "android", "device": "SERIAL", "device_name": "SS S21", "started_at": 1793170000.0,
                                      "ended_at": 0.0, "refresh_hz": 60.0, "layer": "SurfaceView", "capture_threshold": 40,
                                      "capture_dir": "", "captures": [{"t": 3.0, "fps": 50.0, "file": "00m03s_fps50.png"}], "samples": list(samples)})
            path = lc._perf_save_session(997)
            _assert(os.path.isfile(path) and not os.path.exists(path + ".tmp"), "autosave writes the session file atomically")
            _assert_equal(lc._perf_save_session(123), "", "a stale autosave thread does not write over another session")
            listed = client.get("/api/perf/sessions").get_json()["sessions"]
            _assert_equal(len(listed), 1, "saved session is listed")
            item = listed[0]
            _assert_equal((item["avg_fps"], item["low_fps"], item["jank"], item["peak_memory"], item["captures"], item["duration"]),
                          (55.0, 50.0, 3, 950.0, 1, 4.0), "summary skips probe and 0 FPS seconds like the tiles")
            _assert(item["recording"] and not item["complete"], "a live session is marked recording, not complete")
            _assert_equal(client.post("/api/perf/sessions/delete", json={"id": item["id"]}).status_code, 409, "the live session cannot be deleted")
            stopped = client.post("/api/perf/stop").get_json()
            _assert_equal(stopped["saved"], "com.game_20261028_150000", "Stop writes the final file")
            item = client.get("/api/perf/sessions").get_json()["sessions"][0]
            _assert(item["complete"] and not item["recording"], "a stopped session is complete")
            loaded = client.get(f"/api/perf/sessions/{item['id']}").get_json()["session"]
            _assert_equal((loaded["samples"], loaded["device_name"], loaded["captures"][0]["file"]), (samples, "SS S21", "00m03s_fps50.png"),
                          "a loaded session has everything the charts need")
            _assert_equal(client.get("/api/perf/sessions/..%2Fsecret").status_code, 404, "session ids are validated")
            _assert_equal(client.post("/api/perf/sessions/delete", json={"id": "../x"}).status_code, 404, "delete validates ids")
            _assert_equal(client.post("/api/perf/sessions/delete", json={"id": item["id"]}).status_code, 200, "a stopped session can be deleted")
            _assert_equal(client.get("/api/perf/sessions").get_json()["sessions"], [], "deleted session is gone")
        finally:
            lc._perf_sessions_root = original_root
            with lc.perf_lock:
                lc.perf_state.update({"session": 0, "running": False, "record_id": "", "samples": [], "captures": [], "ended_at": 0.0})
    html = client.get("/").get_data(as_text=True)
    for needle in ('id="perfSessionsBtn"', 'id="perfSessionsModal"', 'id="perfViewBanner"', "async function perfLoadSaved(id)",
                   "if (perf.viewing) {", "body: JSON.stringify(perf.viewing ? { session: perf.viewing.id } : {}),"):
        _assert(needle in html, f"recorded sessions UI is missing {needle}")


def test_package_history_multi_select() -> None:
    """Recorded Log keeps rows picked by dragging (the click lands on tbody) and supports Shift+click ranges."""
    html = lc.app.test_client().get("/").get_data(as_text=True)
    _assert("if (!e.target.closest('#packageHistoryTableBody') && !e.target.closest('#logDetailModal')) {" in html,
            "a drag across rows must not be treated as a click outside them")
    _assert("if (!e.target.closest('#packageHistoryTableBody tr.package-history-row') && !e.target.closest('#logDetailModal'))" not in html,
            "the row-only check cleared multi-row selections")
    _assert("if (e.shiftKey && historySelectionAnchor !== null) {" in html and "let historySelectionAnchor = null;" in html,
            "Shift+click selects a range in Recorded Log")
    live_clear = html[html.index("function clearPackageLiveSelection() {"):]
    live_clear = live_clear[:live_clear.index("\n        }\n")]
    _assert("endPackageRowDrags()" not in live_clear and "isSelectingHistoryRows" not in live_clear,
            "clearing the live table on mousedown must not end a Recorded Log drag")
    _assert("if (e.target.closest('button, input, select, textarea, label, a')) return;" in html,
            "Recorded Log filters and buttons keep the selected rows")
    _assert("'packageHistoryFilterInput'" not in html[html.index("// Only switching or clearing sessions drops the selection"):][:400],
            "focusing a Recorded Log filter must not clear the selection")
    _assert("function revealSelectedPackageHistoryRow()" in html and "match.scrollIntoView({ block: 'center' });" in html,
            "after Clear filter the selected row is found and centered")


def test_log_detail_joins_split_json() -> None:
    """Convert JSON joins a log that logcat split over several lines (each repeating the text before the JSON)."""
    html = lc.app.test_client().get("/").get_data(as_text=True)
    for needle in ("function groupSplitLogRows(rows)", "function jsonLooksTruncated(text)",
                   "const JSON_START_PATTERN = /", "function stripSharedTagHead(part, prefix) {",
                   "else if (prefix.trim()) part = stripSharedTagHead(part, prefix);",
                   "const outputs = groupSplitLogRows(rows).map((group, idx) => {", "joined ${group.rows.length} lines",
                   "function expandNestedJson(value, depth = 0) {", "const parsed = expandNestedJson(JSON.parse(jsonStr));",
                   "const IOS_SYSLOG_HEADER_PATTERN = /", "LOGCAT_HEADER_PATTERN.exec(text || '') || IOS_SYSLOG_HEADER_PATTERN.exec(text || '')"):
        _assert(needle in html, f"split-log JSON join is missing {needle}")
    # iOS syslog writes a backslash as \134; both parts are decoded before the
    # JSON is read, so an iOS split config joins like an Android one.
    for needle in ("function decodeIosSyslogEscapes(text) {", r"return source.replace(pattern, part => part === '\\134' ? '\\' : LOG_BACKSLASH);",
                   "const first = decodeIosSyslogEscapes(logMessageCore(",
                   "let part = decodeIosSyslogEscapes(logMessageCore("):
        _assert(needle in html, f"iOS split-log JSON join is missing {needle}")
    _run_split_json_join_in_js(html)


def _run_split_json_join_in_js(html: str) -> None:
    """Run the page's join code (JavaScriptCore via osascript, macOS) on real split logs."""
    if not shutil.which("osascript"):
        return
    start = html.index("function extractJsonFromText(text) {")
    js = html[start:html.index("function extractEventName(text) {")]
    start = html.index("const LOGCAT_HEADER_PATTERN = /")
    js += html[start:html.index('// Values like "_currentValueString"')]
    head = "10:38:46.002 SS S21 Unity 12-10 10:38:46.002 20298 20411 I Unity   : [[Firebase,RemoteConfig]] "
    firebase_rows = [
        head + 'MobileFirebaseRemoteConfigService->_LogConfigs: {"label":"allConfigs","defaultValue":"{\\"rewards\\":[{\\"step\\":9,\\"re',
        head + 'ward\\":{\\"hint\\":3},\\"note\\":\\"Chest\\"},{\\"step\\":18,\\"reward\\":{\\"booster_r',
        head + 'adar_seconds\\":900}}]}"}',
    ]
    old_rows = ['10-28 14:51:52.553 14638 14787 I Unity   : [RemoteConfig] Svc->Get: {"a":"12',
                '10-28 14:51:52.553 14638 14787 I Unity   : [RemoteConfig] Svc->Get: 34","b":[1,2]}']
    # iOS: non-ASCII characters are \\M-x / \\M^x bytes, which are not valid JSON escapes.
    ios_rows = ['[RemoteConfig] Tips->Get: {"Name":"Tips","_currentValueString":"{\\134"a\\134":\\134"Pixel\\M-b\\M^@\\M^Ys Gi',
                '[RemoteConfig] Tips->Get: ft\\134",\\134"b\\134":\\134"Caf\\M-C\\M-)\\134"}"}']
    script = js + """
function getRowText(r) { return r; } function getRowMessageText(r) { return ''; }
function joinRows(rows) {
  var groups = groupSplitLogRows(rows);
  var json = extractJsonFromText(groups[0].text);
  return {groups: groups.length, rows: groups[0].rows.length, json: json ? JSON.parse(json) : null};
}
JSON.stringify({firebase: joinRows(%s), old: joinRows(%s), ios: joinRows(%s), shown: restoreLogBackslashes(joinRows(%s).json._currentValueString), plain: decodeIosSyslogEscapes('a\\\\100b'),
  tag: '[[Firebase,RemoteConfig]] hi'.search(JSON_START_PATTERN), array: '[Ads] list: [1,2]'.search(JSON_START_PATTERN)});
""" % (json.dumps(firebase_rows), json.dumps(old_rows), json.dumps(ios_rows), json.dumps(ios_rows))
    with tempfile.NamedTemporaryFile("w", suffix=".js", delete=False, encoding="utf-8") as handle:
        handle.write(script)
    try:
        proc = subprocess.run(["osascript", "-l", "JavaScript", handle.name], capture_output=True, text=True, timeout=30)
    finally:
        os.unlink(handle.name)
    _assert(proc.returncode == 0, f"split-log JS failed: {proc.stderr.strip()[:300]}")
    result = json.loads(proc.stdout.strip())
    firebase = result["firebase"]
    _assert_equal((firebase["groups"], firebase["rows"]), (1, 3),
                  "a [[Firebase,RemoteConfig]] log split over 3 lines must join into one")
    inner = json.loads(firebase["json"]["defaultValue"])
    _assert_equal(inner["rewards"][0], {"step": 9, "reward": {"hint": 3}, "note": "Chest"},
                  "the repeated [[Firebase,RemoteConfig]] tag must be dropped from continuation lines")
    _assert_equal(inner["rewards"][1]["reward"], {"booster_radar_seconds": 900}, "words cut across lines must rejoin")
    _assert_equal(result["ios"]["rows"], 2, "an iOS log with non-ASCII text must join")
    _assert_equal(result["shown"], '{"a":"Pixel\\M-b\\M^@\\M^Ys Gift","b":"Caf\\M-C\\M-)"}',
                  "only \\134 is dropped to read the JSON: the text stays exactly as the phone logged it")
    _assert_equal(result["plain"], "a\\100b", "text without iOS escapes is left alone")
    _assert_equal(result["old"]["json"], {"a": "1234", "b": [1, 2]}, "a log that repeats the whole prefix still joins")
    _assert_equal((result["tag"], result["array"]), (-1, 12), "a [[Tag,Tag]] prefix is not JSON; a [1,2] array still is")

def test_performance_ios_tool_detection() -> None:
    """The app finds a Python with pymobiledevice3 >= 9.30, or says per platform what to install."""
    original_run, original_candidates = lc.subprocess.run, lc._perf_python_candidates
    results = {}

    def fake_run(command, **kwargs):
        code = command[-1]
        key = (command[0], "probe" if "userspace_tunnel" in code else "python")
        out, err, rc = results.get(key, ("", "not found", 1))
        return types.SimpleNamespace(stdout=out, stderr=err, returncode=rc)

    try:
        lc.subprocess.run = fake_run
        lc._perf_python_candidates = lambda: [["/old/python3"], ["/good/python3"]]
        results.update({
            ("/old/python3", "probe"): ("", "ModuleNotFoundError: No module named 'pymobiledevice3.remote.userspace_tunnel'", 1),
            ("/old/python3", "python"): ("/old/python3\n3.11\n", "", 0),
            ("/good/python3", "probe"): ("/good/python3\n11.45.0\n", "", 0),
        })
        status = lc._perf_detect_ios_tool()
        _assert_equal((status["installed"], status["python"], status["version"]), (True, "/good/python3", "11.45.0"),
                      "the first interpreter that imports the userspace tunnel wins")
        results.pop(("/good/python3", "probe"))
        status = lc._perf_detect_ios_tool()
        _assert_equal((status["installed"], status["outdated"], status["python_found"]), (False, True, "/old/python3"),
                      "an old pymobiledevice3 is reported as outdated")
        _assert_equal(status["install_command"], "/old/python3 -m pip install --user -U pymobiledevice3", "install with that Python")
        results.clear()
        results[("/good/python3", "python")] = ("/good/python3\n3.8\n", "", 0)
        status = lc._perf_detect_ios_tool()
        _assert_equal((status["installed"], status["python_found"], status["install_command"]), (False, "", ""),
                      "no Python 3.9+: the page asks to install Python first")
    finally:
        lc.subprocess.run, lc._perf_python_candidates = original_run, original_candidates
    _assert_equal(lc._perf_install_command("/opt/homebrew/bin/python3"),
                  "/opt/homebrew/bin/python3 -m pip install --user -U --break-system-packages pymobiledevice3",
                  "Homebrew Python needs --break-system-packages for a user install")
    _assert_equal(lc._perf_install_command("C:/Program Files/Python312/python.exe"),
                  '"C:/Program Files/Python312/python.exe" -m pip install --user -U pymobiledevice3', "paths with spaces are quoted")
    original_status = lc._perf_ios_tool_status
    try:
        lc._perf_ios_tool_status = lambda refresh=False, wait=True: {"installed": False, "python": "", "version": "", "outdated": False,
                                                                    "python_found": "", "python_version": "", "install_command": "",
                                                                    "platform": "windows"}
        _assert_equal(lc._perf_ios_python(), "", "no interpreter while pymobiledevice3 is missing")
        data = lc.app.test_client().get("/api/perf/ios-tool").get_json()
        _assert(data["ok"] and data["installed"] is False and data["platform"] == "windows", "status API reports the check")
    finally:
        lc._perf_ios_tool_status = original_status
    html = lc.app.test_client().get("/").get_data(as_text=True)
    for needle in ('id="perfIosToolBanner"', 'id="perfIosToolToast"', 'id="perfIosToolCommands"', "async function perfCheckIosTool(refresh = false)",
                   "{ name: 'macOS', current: !win,", "{ name: 'Windows', current: win,", "py -m pip install --user -U pymobiledevice3",
                   "if (status?.platform === 'ios') perfCheckIosTool();", "&& !inPerformance && onIos));"):
        _assert(needle in html, f"pymobiledevice3 notice is missing {needle}")


def test_performance_restart_on_game_switch() -> None:
    """Switching game while recording turns Stop into Restart, which starts a fresh session (chart reset)."""
    html = lc.app.test_client().get("/").get_data(as_text=True)
    for needle in ("function perfWantsRestart() {", "btn.textContent = restart ? 'Restart' : running ? 'Stop' : 'Start';",
                   "if (perf.running && !perfWantsRestart()) {", "perf.sessionPackage = data.package || '';",
                   "document.getElementById('perfPackageInput').addEventListener('input', () => perfSyncControls());"):
        _assert(needle in html, f"restart on game switch is missing {needle}")
    client = lc.app.test_client()
    original_devices, original_python, original_root = list(lc.connected_devices_info), lc._perf_ios_python, lc._perf_sessions_root
    with tempfile.TemporaryDirectory() as temp_dir:
        try:
            lc._perf_sessions_root = lambda: temp_dir
            lc.connected_devices_info = [{"id": "00008120-TEST", "name": "Test iPhone", "platform": "ios"}]
            lc._perf_ios_python = lambda: ""
            first = client.post("/api/perf/start", json={"device": "00008120-TEST", "package": "PixelArt"}).get_json()["session"]
            with lc.perf_lock:
                lc.perf_state["samples"].append({"t": 1.0, "fps": 60.0})
            second = client.post("/api/perf/start", json={"device": "00008120-TEST", "package": "TrainIdle"}).get_json()["session"]
            status = client.get("/api/perf/status").get_json()
            _assert_equal((second, status["package"], status["total"]), (first + 1, "TrainIdle", 0), "restart = new session, empty chart")
            saved = [s["package"] for s in client.get("/api/perf/sessions").get_json()["sessions"]]
            _assert("PixelArt" in saved, "the first game's session is saved when the new one starts")
        finally:
            client.post("/api/perf/stop")
            lc.connected_devices_info = original_devices
            lc._perf_ios_python = original_python
            lc._perf_sessions_root = original_root


def test_clipboard_fallback_for_windows_app() -> None:
    """Copy buttons fall back to the local server's clipboard (Qt WebEngine blocks page clipboard writes)."""
    client = lc.app.test_client()
    original = lc._set_system_clipboard
    copied = []
    try:
        lc._set_system_clipboard = lambda text: copied.append(text)
        res = client.post("/api/clipboard", json={"text": "py -m pip install --user -U pymobiledevice3"})
        _assert_equal((res.status_code, copied), (200, ["py -m pip install --user -U pymobiledevice3"]), "the app window can copy")
        res = client.post("/api/clipboard", json={"text": "x"}, environ_base={"REMOTE_ADDR": "192.168.1.20"})
        _assert_equal((res.status_code, len(copied)), (403, 1), "a LAN browser cannot set this computer's clipboard")
        _assert_equal(client.post("/api/clipboard", json={"text": ""}).status_code, 400, "empty text is refused")
        def boom(text):
            raise RuntimeError("no clipboard")
        lc._set_system_clipboard = boom
        _assert_equal(client.post("/api/clipboard", json={"text": "x"}).status_code, 500, "a failing clipboard reports an error")
    finally:
        lc._set_system_clipboard = original
    html = client.get("/").get_data(as_text=True)
    for needle in ("if (['127.0.0.1', 'localhost', '[::1]'].includes(location.hostname)) {", "fetch('/api/clipboard', {",
                   "btn.textContent = ok ? 'Copied' : 'Selected: press Ctrl+C';"):
        _assert(needle in html, f"clipboard fallback is missing {needle}")
    source = (ROOT / "Log_checker.py").read_text(encoding="utf-8")
    _assert("def _set_windows_clipboard(text):" in source and "cf_unicodetext, gmem_moveable = 13, 0x0002" in source,
            "Windows uses the Win32 clipboard API (clip.exe as a fallback)")


def test_performance_help_tooltips() -> None:
    """Every Performance item has a plain-language ? help: click opens, outside click/Esc closes, hover opens after 3 s."""
    import re as _re
    html = lc.app.test_client().get("/").get_data(as_text=True)
    start = html.index('id="tabContentPerformance"')
    tab = html[start:html.index("<!-- TAB 8: Package -->", start)]
    keys = set(_re.findall(r'data-perf-help="([a-z_]+)"', tab))
    keys |= {f"mem_{k}" for k in _re.findall(r"\{ key: '([a-z_]+)', label: '[^']+', color", html[html.index("const PERF_MEM_SERIES_BY_PLATFORM"):])[:7]}
    expected = {"device", "package", "preset", "foreground", "clear_captures", "sessions", "start", "capture", "open_captures", "fps_now", "fps_avg", "fps_low", "jank",
                "mem_now", "mem_peak", "duration", "fps_chart", "mem_chart",
                "mem_total_pss", "mem_graphics", "mem_native", "mem_java", "mem_rss", "mem_footprint", "mem_resident"}
    _assert_equal(keys, expected, "Performance items with a ? help")
    help_block = html[html.index("const PERF_HELP = {"):html.index("const perfHelp = {")]
    for key in expected:
        _assert(f"            {key}: [" in help_block, f"help text missing for {key}")
    for needle in ("const PERF_HELP_HOVER_MS = 3000;", "function perfInitHelp()", "function perfHideHelp()",
                   "e.key === 'Escape'", "perfHelp.pop.contains(e.target)", ".perf-help-btn {", "#perfHelpPop {"):
        _assert(needle in html, f"help tooltip contract missing: {needle}")
    _assert('title="5th percentile' not in tab and 'title="Use the app' not in tab, "native titles would fight the ? help")


def _assert_performance_ios_versions() -> None:
    """The helper picks the connection by iOS version, and finds the app on screen without foregroundRunning."""
    import ast
    import asyncio
    import contextlib
    tree = ast.parse(lc.PERF_IOS_HELPER_SOURCE)
    wanted = {"ios_version", "developer_services", "app_path", "resolve_bundle", "AppStates", "mount_developer_image"}
    tree.body = [node for node in tree.body if getattr(node, "name", "") in wanted]
    _assert_equal({node.name for node in tree.body}, wanted, "helper parts are missing")
    platform = types.SimpleNamespace(platform="win32")

    class FakeTunnel:
        def __init__(self, serial):
            self.serial = serial

        async def __aenter__(self):
            return ("userspace", self.serial)

        async def __aexit__(self, *_exc):
            return None

    scope = {"asyncio": asyncio, "contextlib": contextlib, "sys": platform, "UserspaceRsdTunnel": FakeTunnel, "emit": lambda **_e: None}
    exec(compile(tree, "perf_ios_helper_parts", "exec"), scope)

    async def provider(version):
        lockdown = types.SimpleNamespace(product_version=version)
        async with scope["developer_services"](lockdown, "udid") as services:
            return "usb" if services is lockdown else services

    for version, expected in (("15.5", "usb"), ("16.7.12", "usb"), ("17.4", ("userspace", "udid")), ("26", ("userspace", "udid"))):
        _assert_equal(asyncio.run(provider(version)), expected, f"iOS {version} connection")
    try:
        asyncio.run(provider("17.3.1"))
        raise AssertionError("iOS 17.0-17.3 must be refused on Windows")
    except RuntimeError as exc:
        _assert("ios_17_early_needs_mac" in str(exc), f"wrong reason: {exc}")

    states = scope["AppStates"]()

    def note(path, state):
        states.update(("applicationStateNotification:", [{"execName": path, "state_description": state}]))

    game, settings = "/private/var/containers/Bundle/Application/A/PixelArt.app", "/Applications/Preferences.app"
    on_screen = scope["app_path"](game)
    _assert_equal(on_screen, "/var/containers/Bundle/Application/A/PixelArt.app", "both spellings of a path must match")
    note(settings, "Suspended")
    note(game, "Running")
    note("/Applications/StoreKitUIService.app", "Running")
    _assert_equal(states.on_screen(), on_screen, "a store sheet inside the game is not another app")
    note(settings, "Running")
    _assert_equal(states.on_screen(), settings, "the last opened app is on screen")
    note(settings, "Suspended")
    _assert_equal(states.on_screen(), on_screen, "back to the game that never stopped running")
    note(game, "Suspended")
    _assert_equal(states.on_screen(), "", "the home screen shows no app")
    states.update(("other:", []))
    states.update({"unexpected": True})
    html = lc.app.test_client().get("/").get_data(as_text=True)
    for needle in ("/ios_17_early_needs_mac/.test(text)", "/ddi_failed/.test(text)", "/native_tunnel/.test(text)"):
        _assert(needle in html, f"Performance has no message for {needle}")


def test_performance_ios_monitor() -> None:
    """iOS Performance: pymobiledevice3 helper events become samples/captures; devices carry their platform."""
    launcher = lc._perf_python_from_launcher
    trampoline = "#!/bin/sh\n" + "'''exec' \"/long path/bin/python3\" \"$0\" \"$@\"\n" + "' '''\n"
    _assert_equal(launcher("/v/bin/pymobiledevice3", "#!/v/bin/python\nimport sys\n"), "/v/bin/python", "plain shebang")
    _assert_equal(launcher("/v/bin/pymobiledevice3", trampoline), "/long path/bin/python3", "pip /bin/sh trampoline with spaces")
    _assert_equal(launcher("/v/bin/pymobiledevice3", "no shebang"), "", "a non-script launcher gives no interpreter")
    _assert_equal(launcher("C:/none/Scripts/pymobiledevice3.exe", ""), "", "a Windows launcher needs python.exe next to it")
    compile(lc.PERF_IOS_HELPER_SOURCE, "perf_ios_helper", "exec")
    for needle in ("UserspaceRsdTunnel", "foregroundRunning", "process_identifier_for_bundle_identifier", "graphics.fps()", '"shot"',
                   '"CFBundleExecutable"', '"prebuffer"', "at - FPS_WINDOW_SECONDS", 'emit(event="foreground", on=await on_screen())'):
        _assert(needle in lc.PERF_IOS_HELPER_SOURCE, f"iOS helper is missing {needle}")
    _assert_performance_ios_versions()
    for name in ("PERF_IOS_HELPER_SOURCE", "IOS_CLEAR_DATA_HELPER_SOURCE"):
        source = getattr(lc, name)
        _assert(source.count("create_using_usbmux(") == source.count('create_using_usbmux(serial=udid, connection_type="USB")') > 0,
                f"{name} must use the USB cable only")

    class FakeHelper:
        def __init__(self):
            self.stdin = io.StringIO()

    with tempfile.TemporaryDirectory() as temp_dir:
        folder = os.path.join(temp_dir, "com.game_20261028_100000")
        helper, status = FakeHelper(), {"memory": None, "in_drop": False, "pending": {}}
        with lc.perf_lock:
            lc.perf_state.update({"session": 991, "running": True, "started_mono": 100.0, "samples": [], "error": "ios_connecting",
                                  "capture_threshold": 40, "capture_dir": folder, "captures": [], "capture_busy": False, "last_capture_mono": 0.0})
        try:
            apply = lambda event, now: lc._perf_ios_apply_event(991, helper, event, now, status)
            apply({"event": "ready"}, 100.5)
            _assert_equal(lc.perf_state["error"], "", "ready clears the connecting state")
            _assert_equal(helper.stdin.getvalue(), "prebuffer 1\n", "capture on: the helper keeps recent screenshots")
            helper.stdin = io.StringIO()
            apply({"event": "memory", "pid": 7, "footprint": 664930184, "resident": 398983168}, 101.0)
            apply({"event": "fps", "fps": 59, "at": 5000.0}, 101.2)
            _assert_equal(lc.perf_state["samples"][-1], {"t": 1.2, "fps": 59.0, "mem": {"footprint": 634.1, "resident": 380.5}}, "iOS sample in MB")
            apply({"event": "fps", "fps": 30, "at": 5001.0}, 102.2)
            shot = os.path.join(folder, "00m02s_fps30.png")
            _assert_equal(helper.stdin.getvalue(), f"save 5001.0 {shot}\n", "a drop saves a frame from inside the measured second")
            _assert(lc.perf_state["capture_busy"] and os.path.isdir(folder), "capture slot taken and folder ready")
            apply({"event": "shot", "path": shot, "ok": True}, 102.9)
            _assert_equal(lc.perf_state["captures"], [{"t": 2.2, "fps": 30.0, "file": "00m02s_fps30.png"}], "iOS capture recorded")
            _assert(not lc.perf_state["capture_busy"], "capture slot released after the shot")
            apply({"event": "memory", "pid": 0}, 103.0)
            apply({"event": "fps", "fps": 0}, 103.2)
            _assert_equal((lc.perf_state["error"], "mem" in lc.perf_state["samples"][-1]), ("app_not_running", False), "a closed app is reported")
            apply({"event": "memory", "pid": 7, "footprint": 664930184, "resident": 398983168}, 103.5)
            apply({"event": "foreground", "on": False}, 103.6)
            samples_before = len(lc.perf_state["samples"])
            apply({"event": "fps", "fps": 20, "at": 5004.0}, 104.2)
            _assert_equal((lc.perf_state["error"], lc.perf_state["samples"][-1].get("fps"), len(lc.perf_state["samples"]) - samples_before),
                          ("app_not_on_screen", None, 1), "another app on screen: display FPS is not recorded, memory is")
            _assert_equal(len(lc.perf_state["captures"]), 1, "no capture while the game is not on screen")
            apply({"event": "foreground", "on": True}, 105.0)
            _assert_equal(lc.perf_state["error"], "", "back on screen clears the pause")
            apply({"event": "error", "error": "DeveloperModeIsNotEnabledError"}, 104.0)
            _assert_equal(lc.perf_state["error"], "ios_error: DeveloperModeIsNotEnabledError", "helper errors are surfaced")
        finally:
            with lc.perf_lock:
                lc.perf_state.update({"session": 0, "running": False, "samples": [], "error": "", "captures": [], "capture_busy": False})

    original_devices, original_python = list(lc.connected_devices_info), lc._perf_ios_python
    client = lc.app.test_client()
    try:
        lc.connected_devices_info = [{"id": "00008120-TEST", "name": "Test iPhone", "platform": "ios"}]
        lc._perf_ios_python = lambda: ""
        devices = client.get("/api/perf/devices").get_json()["devices"]
        _assert_equal(devices, [{"id": "00008120-TEST", "name": "Test iPhone", "platform": "ios"}], "devices carry their platform")
        started = client.post("/api/perf/start", json={"device": "00008120-TEST", "package": "DVS.BDS1-0"})
        _assert_equal(started.status_code, 200, "iOS bundle ids with a hyphen are accepted")
        _assert_equal(client.post("/api/perf/start", json={"device": "00008120-TEST", "package": "Con Cung"}).status_code, 200,
                      "iOS takes the bundle name Package Log uses, spaces included")
        _assert_equal(client.post("/api/perf/start", json={"device": "00008120-TEST", "package": "../x"}).status_code, 400,
                      "bundle names are still validated")
        deadline = time.time() + 5
        while time.time() < deadline and client.get("/api/perf/status").get_json()["error"] != "ios_tool_missing":
            time.sleep(0.05)
        status = client.get("/api/perf/status").get_json()
        _assert_equal((status["platform"], status["error"]), ("ios", "ios_tool_missing"), "missing pymobiledevice3 is reported, not crashed")
        _assert_equal(client.get("/api/perf/foreground?device=00008120-TEST").status_code, 502, "foreground without the tool fails cleanly")
    finally:
        client.post("/api/perf/stop")
        lc.connected_devices_info = original_devices
        lc._perf_ios_python = original_python
    html = client.get("/").get_data(as_text=True)
    for needle in ("const PERF_MEM_SERIES_BY_PLATFORM", "{ key: 'footprint', label: 'Footprint'", "ios_tool_missing:",
                   "perf.platform === 'ios' ? 'n/a'", 'id="perfMemNowLabel"', "function perfErrorText(error)",
                   'id="perfPresetSelect"', "ios ? 'Bundle:' : 'Package:'", "function perfRenderPresets()", "app_not_installed:",
                   "app_not_on_screen:", "perf.error === 'app_not_on_screen'",
                   "socket.on('device_status', (status) => {", "if (key === perfDeviceKey) return;"):
        _assert(needle in html, f"iOS Performance UI is missing {needle}")


def test_specific_filter_boxes_compact() -> None:
    """Specific Validator filter boxes have a fixed height, level with the last Source Filter option."""
    text = (ROOT / "Log_checker.py").read_text(encoding="utf-8", errors="ignore")
    for id_ in ("specificEventInput", "specificParamInput"):
        _assert(f'<textarea id="{id_}" class="w-full h-[4.25rem] resize-none p-2 border rounded-md shadow-sm"' in text, f"{id_} must keep the compact fixed height")


def test_ui_zoom_setting_contract() -> None:
    """Text zoom is saved server-side and rendered into the page; the default is 85%."""
    original_data_dir = os.environ.get("EVENTINSPECTOR_DATA_DIR")
    with tempfile.TemporaryDirectory() as temp_dir:
        os.environ["EVENTINSPECTOR_DATA_DIR"] = temp_dir
        try:
            settings_path = os.path.join(temp_dir, "ui_settings.json")
            client = lc.app.test_client()
            html = client.get("/").get_data(as_text=True)
            _assert_equal(lc.UI_DEFAULT_ZOOM, 0.85, "default text size must be 85%")
            _assert('data-ui-zoom="0.85" style="font-size: 13.6px;"' in html, "a new machine must start at the 85% default")
            _assert('title="Reset to the default size (Ctrl/Cmd 0)">85%</button>' in html, "the reset button must show the current size")
            for needle in ('id="uiZoomOut"', 'id="uiZoomReset"', 'id="uiZoomIn"', "function stepUiZoom(direction)",
                           "fetch('/api/ui-settings'", "if (e.key === '-' || e.key === '_')",
                           "var UI_DEFAULT_ZOOM = 0.85;", "applyUiZoom(UI_DEFAULT_ZOOM)"):
                _assert(needle in html, f"zoom UI contract missing: {needle}")
            _assert_equal(client.post("/api/ui-settings", json={"zoom": 0.33}).status_code, 400, "zoom outside the levels must be refused")
            _assert_equal(client.post("/api/ui-settings", json={"zoom": "x"}).status_code, 400, "non-numeric zoom must be refused")
            _assert('<div id="appHeader" class="bg-white rounded-xl shadow-md p-4 mb-4 flex-shrink-0">' in html, "header must be visible by default")
            _assert('>Hide Top</button>' in html and "function applyTopHidden(hidden)" in html, "Hide Top toggle is missing")
            # Hide Top alone must not pin the zoom: a later default must still apply.
            _assert_equal(client.post("/api/ui-settings", json={"hide_top": True}).get_json(), {"ok": True, "zoom": 0.85, "hide_top": True, "theme": "light", "ios_os_trace": False}, "hide_top was not saved")
            with open(settings_path, encoding="utf-8") as handle:
                _assert_equal(json.load(handle), {"hide_top": True}, "only the values the user changed may be stored")
            _assert_equal(client.post("/api/ui-settings", json={"zoom": 1.1}).get_json(), {"ok": True, "zoom": 1.1, "hide_top": True, "theme": "light", "ios_os_trace": False}, "zoom must save without resetting hide_top")
            _assert_equal(client.post("/api/ui-settings", json={"hide_top": "yes"}).status_code, 400, "non-boolean hide_top must be refused")
            _assert_equal(client.post("/api/ui-settings", json={}).status_code, 400, "an empty settings update must be refused")
            # Dark mode: light by default, saved server-side, rendered as <html class="dark">.
            _assert('role="switch" aria-checked="false"' in html and "function applyUiTheme(dark)" in html and 'style="font-size: 13.6px;">' in html, "light theme must be the default")
            for needle in ("html.dark .bg-white", "html.dark .indiez-logo", "--perf-chart-grid", "inkOf('--perf-chart-axis'",
                           "&theme=${theme}", "postMessage({ type: 'eventinspector-theme', dark }"):
                _assert(needle in html, f"dark mode contract missing: {needle}")
            _assert('.hover\\\\:' not in html and '.hover\\:bg-gray-50:hover' in html, "dark hover selectors must reach the page with one escaping backslash")
            services_text = (ROOT / "services_checker" / "app.py").read_text(encoding="utf-8")
            for needle in ("get('theme') === 'dark'", "event.source !== window.parent", "event.data.type !== 'eventinspector-theme'", "html.dark .card"):
                _assert(needle in services_text, f"Services Checker dark mode contract missing: {needle}")
            _assert_equal(client.post("/api/ui-settings", json={"theme": "blue"}).status_code, 400, "unknown theme must be refused")
            _assert_equal(client.post("/api/ui-settings", json={"theme": "dark"}).get_json(), {"ok": True, "zoom": 1.1, "hide_top": True, "theme": "dark", "ios_os_trace": False}, "theme was not saved")
            html = client.get("/").get_data(as_text=True)
            _assert('data-ui-zoom="1.1" style="font-size: 17.6px;"' in html, "saved zoom is not rendered into the page")
            _assert('flex-shrink-0 hidden">' in html and '>Show Top</button>' in html, "saved hide_top is not rendered into the page")
            _assert('style="font-size: 17.6px;" class="dark">' in html and 'role="switch" aria-checked="true"' in html, "saved dark theme is not rendered into the page")
            with open(settings_path, "w", encoding="utf-8") as handle:
                handle.write("{broken")
            html = client.get("/").get_data(as_text=True)
            _assert('data-ui-zoom="0.85"' in html, "a broken settings file must fall back to the default")
        finally:
            if original_data_dir is None:
                os.environ.pop("EVENTINSPECTOR_DATA_DIR", None)
            else:
                os.environ["EVENTINSPECTOR_DATA_DIR"] = original_data_dir


def test_package_log_clear_view_is_ui_only() -> None:
    html = lc.app.test_client().get("/").get_data(as_text=True)
    _assert(html.count('id="clearPackageViewBtn"') == 1, "Package Log needs exactly one Clear log button")
    start = html.find("document.getElementById('clearPackageViewBtn')?.addEventListener('click'")
    _assert(start != -1, "Clear log button has no click handler")
    handler = html[start:html.find("\n        });", start)]
    _assert("packageClearedAtSeq = lastPackageSeq;" in handler, "Clear log must hide rows up to the newest received row")
    for forbidden in ("fetch(", "socket.emit(", "/api/package-log/clear", "clear_all"):
        _assert(forbidden not in handler, f"Clear log must stay on screen only, found {forbidden}")
    for needle in (
        "const live = lastPackageLogs.filter(row => row.seq > packageClearedAtSeq",
        "if (!oldest || !oldest.seq || oldest.seq <= packageClearedAtSeq + 1) return;",
        "row.seq < beforeSeq && row.seq > packageClearedAtSeq",
    ):
        _assert(needle in html, f"Clear log contract missing: {needle}")
    reset = html[html.find("function resetPackageLogStore("):]
    _assert("packageClearedAtSeq = 0;" in reset[:reset.find("function scheduleLivePackageRender(")],
            "a new stream must show all its rows again")


def test_package_log_delta_ui_contract() -> None:
    html = lc.app.test_client().get("/").get_data(as_text=True)
    for needle in (
        "socket.on('package_log_delta'",
        "socket.on('package_log_reset'",
        "socket.emit('package_log_sync'",
        "if (l && l.seq) return 'seq:' + l.seq;",
    ):
        _assert(needle in html, f"Package Log delta UI contract missing: {needle}")
    _assert("socket.on('package_log_cache'" not in html, "the full-snapshot Package Log listener must be gone")
    for needle in (
        "const PACKAGE_STORE_MAX_ROWS = 200000;",
        'class="package-log-spacer"',
        "function renderPackageViewport(",
        "function packageRowCellTexts(row)",
        "for (let i = minIdx; i <= maxIdx; i++) selectedPackageRowKeys.add(getPackageRowKey(packageView[i]));",
        'id="packageNewRowsBtn"',
        "#packageLogTableBody tr.package-log-row td {",
        "socket.on('package_log_db_status'",
        "function loadOlderPackageRows(",
        "if (scrolledUp && container.scrollTop < packageRowHeight * 30) loadOlderPackageRows();",
        "setPackageOlderStatus(packageOlderExhausted && packageHistoryPrefix.length ? 'Đã tới đầu session' : '', 2500);",
        "if (text && autoHideMs > 0) packageOlderStatusTimer = setTimeout(() => setPackageOlderStatus(''), autoHideMs);",
        "#packageLogTableBody tr.package-log-row { height: 18px; }",
        "function clearPackageLiveSelection()",
        'id="clearPackageFiltersBtn"',
        "document.getElementById('clearPackageFiltersBtn')?.addEventListener('click', () => {",
        "if (target.closest('button, input, select, textarea, label, a, [role=\"button\"], .resizer')) return;",
        "if (filterChanged && selectedPackageRowKeys.size && revealSelectedPackageRow()) return;",
        "function revealSelectedPackageRow()",
        "window.addEventListener('blur', endPackageRowDrags);",
        "if (e.buttons === 0) {",
        "let packageRowHeight = 18;",
        "function releasePackageHistoryPrefix(",
        'id="searchPackageSessionBtn"',
        'id="packageDbWarning"',
        'id="packageHistoryMaintenance"',
        "fetch('/api/package-log/maintenance')",
        "fetch(`/api/package-log/sessions?limit=500&platform=${packageHistoryPlatform}`)",
        "fetch('/api/package-log/retention/apply'",
        "fetch('/api/package-log/compact'",
    ):
        _assert(needle in html, f"virtualized Package Log contract missing: {needle}")
    for removed in ("maxDomRows", "function getPackageSourceLogs", "packageUiMaxRows"):
        _assert(removed not in html, f"the fixed-size Package Log DOM window is back: {removed}")


def test_main_script_has_unique_top_level_names() -> None:
    """A duplicate top-level `function`/`let`/`const` aborts the whole UI script.

    The harness does not execute JavaScript, so guard the cheapest fatal
    mistake directly: one name declared twice at the main script's top level.
    """
    html = lc.app.test_client().get("/").get_data(as_text=True)
    names = re.findall(r"^ {8}(?:async\s+)?(?:function\s*\*?\s*|let\s+|const\s+|var\s+|class\s+)([A-Za-z_$][\w$]*)", html, re.M)
    duplicates = sorted({name for name in names if names.count(name) > 1})
    _assert(not duplicates, f"main UI script declares these names more than once: {duplicates}")


def test_android_package_log_ignores_global_pause() -> None:
    """Package Log's own pause control must not be disabled by global Pause."""
    original_platform = lc.active_platform
    original_paused = lc.is_paused
    original_target = lc.target_package_name
    original_rows = list(lc.package_log_cache)
    original_dedup_seen = {name: set(values) for name, values in lc.record_dedup_seen.items()}
    original_dedup_order = {name: list(values) for name, values in lc.record_dedup_order.items()}
    try:
        lc.active_platform = "android"
        lc.is_paused = True
        lc.target_package_name = "com.nostel.parking.car"
        lc.package_log_cache.clear()
        lc._clear_record_dedup("package")
        package_line = (
            '09-28 14:43:16.087  6927  7783 I Unity : '
            '[Tracking] TrackingService->Track: {"EventName":"ad_impression"}\n'
        )
        fake_process = type("FakeProcess", (), {"stdout": io.StringIO(package_line)})()
        lc.package_log_consumer("android-device", fake_process)
        _assert_equal(len(lc.package_log_cache), 1, "Android Package Log stopped by global Pause")
    finally:
        lc.active_platform = original_platform
        lc.is_paused = original_paused
        lc.target_package_name = original_target
        lc.package_log_cache.clear()
        lc.package_log_cache.extend(original_rows)
        for name in lc.record_dedup_seen:
            lc.record_dedup_seen[name].clear()
            lc.record_dedup_order[name].clear()
        for name, values in original_dedup_seen.items():
            lc.record_dedup_seen[name].update(values)
            lc.record_dedup_order[name].extend(original_dedup_order[name])


def test_ios_package_log_preserves_multiline_records() -> None:
    """Package Log keeps iOS continuation lines while other tabs stay line-based."""
    original_platform = lc.active_platform
    original_target = lc.target_package_name
    original_paused = lc.is_paused
    original_cache = list(lc.package_log_cache)
    original_buffers = dict(lc.active_ios_package_log_buffers)
    try:
        lc.active_platform = "ios"
        lc.target_package_name = "PixelArt"
        lc.is_paused = False
        lc.package_log_cache.clear()
        lc._clear_record_dedup("package")
        lc.active_ios_package_log_buffers.clear()

        record_lines = [
            (
                "Sep 18 17:10:59 iPhone-11-pro PixelArt(AppLovinSDK)[2014] <Notice>: "
                "[AppLovinSdk] DEBUG [ALHealthEventsReporter] Reporting signal_collection_success "
                "with extra parameters {"
            ),
            '    "adapter_version" = "8.5.0.1";',
            '    "network_name" = "YANDEX_BIDDING";',
            "}",
        ]
        for line in record_lines:
            log_obj = lc._normalize_ios_log_line(line, "ios-device")
            lc.process_ios_package_log_stream_line("ios-device", log_obj)

        _assert_equal(len(lc.package_log_cache), 0, "iOS package record should wait for its record boundary")

        next_record = (
            "Sep 18 17:11:00 iPhone-11-pro PixelArt(AppLovinSDK)[2014] <Notice>: "
            "next record"
        )
        lc.process_ios_package_log_stream_line(
            "ios-device",
            lc._normalize_ios_log_line(next_record, "ios-device"),
        )
        _assert_equal(len(lc.package_log_cache), 1, "completed iOS package record was not emitted")
        row = lc.package_log_cache[-1]
        _assert('"adapter_version" = "8.5.0.1";' in row["log"], "adapter_version continuation was dropped")
        _assert('"network_name" = "YANDEX_BIDDING";' in row["message"], "network_name continuation was dropped")
        _assert_equal(row["tag"], "PixelArt", "iOS package process tag was not preserved")

        lc._flush_ios_package_log_buffer("ios-device")
        _assert_equal(len(lc.package_log_cache), 2, "last iOS package record was not flushed")
    finally:
        lc.active_platform = original_platform
        lc.target_package_name = original_target
        lc.is_paused = original_paused
        lc.package_log_cache.clear()
        lc.package_log_cache.extend(original_cache)
        lc.active_ios_package_log_buffers.clear()
        lc.active_ios_package_log_buffers.update(original_buffers)


def test_ios_package_log_tidevice_nul_framing() -> None:
    """Package Log consumes tidevice's NUL-delimited multiline records intact."""
    original_platform = lc.active_platform
    original_target = lc.target_package_name
    original_paused = lc.is_paused
    original_cache = list(lc.package_log_cache)
    original_buffers = dict(lc.active_ios_package_log_frame_buffers)
    try:
        lc.active_platform = "ios"
        lc.target_package_name = "PixelArt"
        lc.is_paused = False
        lc.package_log_cache.clear()
        lc._clear_record_dedup("package")
        lc.active_ios_package_log_frame_buffers.clear()

        first_record = (
            "Sep 18 17:10:59 iPhone-11-pro PixelArt(AppLovinSDK)[2014] <Notice>: "
            "[AppLovinSdk] DEBUG [ALHealthEventsReporter] Reporting signal_collection_success "
            "with extra parameters {\n"
            '    "adapter_version" = "8.5.0.1";\n'
            '    "network_name" = "YANDEX_BIDDING";\n'
            "}"
        )
        second_record = (
            "Sep 18 17:11:00 iPhone-11-pro PixelArt(AppLovinSDK)[2014] <Notice>: "
            "next record"
        )

        # The first record is completed by NUL; the second stays buffered until
        # the next record boundary or reader shutdown.
        lc.process_ios_package_log_stream_chunk(
            "ios-device",
            first_record + "\x00" + second_record,
        )
        _assert_equal(len(lc.package_log_cache), 1, "NUL-framed iOS package record was not emitted")
        row = lc.package_log_cache[-1]
        _assert('"adapter_version" = "8.5.0.1";' in row["log"], "NUL-framed adapter_version was dropped")
        _assert('"network_name" = "YANDEX_BIDDING";' in row["message"], "NUL-framed network_name was dropped")

        lc._flush_ios_package_log_frame_buffer("ios-device")
        _assert_equal(len(lc.package_log_cache), 2, "NUL-framed final package record was not flushed")
    finally:
        lc.active_platform = original_platform
        lc.target_package_name = original_target
        lc.is_paused = original_paused
        lc.package_log_cache.clear()
        lc.package_log_cache.extend(original_cache)
        lc.active_ios_package_log_frame_buffers.clear()
        lc.active_ios_package_log_frame_buffers.update(original_buffers)


def test_ios_package_log_tidevice_newline_stream_does_not_merge_kernel() -> None:
    """A newline tidevice stream must not merge kernel records into the app row."""
    original_platform = lc.active_platform
    original_target = lc.target_package_name
    original_paused = lc.is_paused
    original_cache = list(lc.package_log_cache)
    original_buffers = dict(lc.active_ios_package_log_buffers)
    original_frame_buffers = dict(lc.active_ios_package_log_frame_buffers)
    original_modes = dict(lc.active_ios_package_log_stream_modes)
    try:
        lc.active_platform = "ios"
        lc.target_package_name = "PixelArt"
        lc.is_paused = False
        lc.package_log_cache.clear()
        lc._clear_record_dedup("package")
        lc.active_ios_package_log_buffers.clear()
        lc.active_ios_package_log_frame_buffers.clear()
        lc.active_ios_package_log_stream_modes.clear()

        stream = (
            "Sep 22 16:56:59 Galaxy-iphone PixelArt(AppLovinSDK)[42702] <Notice>: app event {\n"
            '    "adapter_version" = "4.10.0";\n'
            "}\n"
            "Sep 22 16:57:01 Galaxy-iphone kernel[0] <Notice>: IO80211ControllerMonitor::setAMPDUstat unhandled PixelArt marker\n"
            "Sep 22 16:57:01 Galaxy-iphone akd[8532] <Error>: Attestation map does not contain the cert attestation.\n"
        )
        lc.process_ios_package_log_stream_chunk("ios-device", stream)

        _assert_equal(
            lc.active_ios_package_log_stream_modes.get("ios-device"),
            "line",
            "newline iOS stream was misclassified as NUL-framed",
        )
        _assert_equal(len(lc.package_log_cache), 1, "app record was not emitted at the next record boundary")
        row = lc.package_log_cache[-1]
        _assert_equal(row["tag"], "PixelArt", "newline app row tag was not preserved")
        _assert("kernel[0]" not in row["log"], "kernel record was merged into the app row")
        _assert("akd[8532]" not in row["log"], "akd record was merged into the app row")

        lc._flush_ios_package_log_buffer("ios-device")
        _assert_equal(len(lc.package_log_cache), 1, "non-app trailing record was emitted into Package Log")
    finally:
        lc.active_platform = original_platform
        lc.target_package_name = original_target
        lc.is_paused = original_paused
        lc.package_log_cache.clear()
        lc.package_log_cache.extend(original_cache)
        lc.active_ios_package_log_buffers.clear()
        lc.active_ios_package_log_buffers.update(original_buffers)
        lc.active_ios_package_log_frame_buffers.clear()
        lc.active_ios_package_log_frame_buffers.update(original_frame_buffers)
        lc.active_ios_package_log_stream_modes.clear()
        lc.active_ios_package_log_stream_modes.update(original_modes)


def _live_rows_sent(emitted, table):
    """Rows a live table delivered to the UI: flush its queue, then read the deltas."""
    lc._flush_live_table(table)
    event = lc.LIVE_TABLE_DELTA_EVENTS[table]
    return [row for name, payload in emitted if name == event for row in payload["rows"]]


def test_ios_max_load_ads_from_package_frame_contract() -> None:
    """A complete tidevice package frame must also feed the MAX Load Ads parser."""
    original_platform = lc.active_platform
    original_target = lc.target_package_name
    original_paused = lc.is_paused
    original_recording_state = dict(lc.recording_states["LoadAdsExt"])
    original_cache = list(lc.package_log_cache)
    original_rows = list(lc.load_ads_ext_events)
    original_unique = set(lc.unique_load_ads_ext)
    original_buffers = dict(lc.active_ios_package_log_frame_buffers)
    original_max_buffer = dict(lc.incomplete_ios_max_load_ads_logs)
    original_emit = lc.socketio.emit
    original_send_to_sheet = lc.send_to_sheet
    emitted = []
    sheet_rows = []
    try:
        lc.active_platform = "ios"
        lc.target_package_name = "PixelArt"
        lc.is_paused = False
        lc.recording_states["LoadAdsExt"].update({"is_recording": True, "current_sheet": "NG381"})
        lc.package_log_cache.clear()
        lc._clear_record_dedup("package")
        lc.load_ads_ext_events.clear()
        lc.unique_load_ads_ext.clear()
        lc.active_ios_package_log_frame_buffers.clear()
        lc.incomplete_ios_max_load_ads_logs.clear()
        lc.socketio.emit = lambda event, payload: emitted.append((event, payload))
        lc._clear_live_table_pending()
        lc.send_to_sheet = lambda *args: sheet_rows.append(args)

        frame = (
            "Sep 18 17:17:10 iPhone-11-pro PixelArt(AppLovinSDK)[2628] <Notice>: "
            "[AppLovinSdk] DEBUG [ALHealthEventsReporter] Reporting "
            "mediated_ad_viewability_impression_called with extra parameters {\n"
            '    "ad_format" = BANNER;\n'
            '    "adapter_class" = ALChartboostMediationAdapter;\n'
            '    "adapter_version" = "9.14.0.1";\n'
            '    "network_name" = "CHARTBOOST_NETWORK";\n'
            "}"
        )
        lc.process_ios_package_log_stream_chunk("ios-max-frame", frame + "\x00")

        rows = list(lc.load_ads_ext_events)
        _assert_equal(len(rows), 1, "complete tidevice MAX frame was not recorded in Load Ads")
        _assert_equal(rows[0].get("ad_network"), "CHARTBOOST_NETWORK", "package-frame MAX network was not parsed")
        _assert_equal(rows[0].get("ad_format"), "BANNER", "package-frame MAX format was not parsed")
        _assert_equal(len(_live_rows_sent(emitted, "load_ads_ext")), 1, "package-frame MAX row was not emitted")
        _assert_equal(sheet_rows[0][4:], ("LoadAdsExt", "MAX"), "package-frame MAX sheet target was wrong")
    finally:
        lc.active_platform = original_platform
        lc.target_package_name = original_target
        lc.is_paused = original_paused
        lc.recording_states["LoadAdsExt"].clear()
        lc.recording_states["LoadAdsExt"].update(original_recording_state)
        lc.package_log_cache.clear()
        lc.package_log_cache.extend(original_cache)
        lc.load_ads_ext_events.clear()
        lc.load_ads_ext_events.extend(original_rows)
        lc.unique_load_ads_ext.clear()
        lc.unique_load_ads_ext.update(original_unique)
        lc.active_ios_package_log_frame_buffers.clear()
        lc.active_ios_package_log_frame_buffers.update(original_buffers)
        lc.incomplete_ios_max_load_ads_logs.clear()
        lc.incomplete_ios_max_load_ads_logs.update(original_max_buffer)
        lc.socketio.emit = original_emit
        lc.send_to_sheet = original_send_to_sheet


def test_sdk_base_name_matching() -> None:
    """Standard names may share a base label; the trailing - MAX rows stay separate."""
    original_expected_map = lc.sdk_check_expected_map
    original_expected_order = lc.sdk_check_expected_order
    try:
        lc.sdk_check_expected_map = {}
        lc.sdk_check_expected_order = []
        for line in (
            "LevelPlay / ironSource\t9.6.0.0\t9.6.0",
            "MAX / AppLovin\t\t13.6.4",
            "LINE Ads/FiveAd\t5.8.0.0\t3.1.1",
            "ironSource - MAX\t9.6.0.0.1",
            "MAX / AppLovin - MAX\t\t13.6.4",
            "LINE Ads/FiveAd - MAX\t3.1.1.1",
        ):
            parsed = lc._parse_sdk_expected_line(line)
            _assert(parsed is not None, f"SDK row cannot be parsed: {line}")
            lc._register_sdk_expected(
                parsed["network"],
                adapter=parsed.get("adapter", ""),
                sdk=parsed.get("sdk", ""),
                source=parsed.get("source", ""),
                match_network=parsed.get("match_network", ""),
            )

        _assert_equal(
            lc._match_sdk_expected_key("IronSource"),
            lc._normalize_sdk_network_name("LevelPlay / ironSource"),
            "IronSource must match the standard LevelPlay / ironSource row",
        )
        _assert_equal(
            lc._match_sdk_expected_key("AppLovin"),
            lc._normalize_sdk_network_name("MAX / AppLovin"),
            "AppLovin must match the standard MAX / AppLovin row",
        )
        _assert_equal(
            lc._match_sdk_expected_key("Line"),
            lc._normalize_sdk_network_name("LINE Ads/FiveAd"),
            "Line must match the standard LINE Ads/FiveAd row",
        )
        _assert_equal(
            lc._match_sdk_expected_key("IronSource - MAX"),
            lc._normalize_sdk_network_name("ironSource - MAX"),
            "IronSource - MAX must match only the MAX row",
        )
        _assert_equal(
            lc._match_sdk_expected_key("AppLovin - MAX"),
            lc._normalize_sdk_network_name("MAX / AppLovin - MAX"),
            "AppLovin - MAX must match only the MAX row",
        )
        _assert_equal(
            lc._match_sdk_expected_key("Line - MAX"),
            lc._normalize_sdk_network_name("LINE Ads/FiveAd - MAX"),
            "Line - MAX must match only the LINE Ads/FiveAd MAX row",
        )
        _assert(
            lc._match_sdk_expected_key("AppLovin") != lc._normalize_sdk_network_name("MAX / AppLovin - MAX"),
            "standard AppLovin must not match the trailing - MAX row",
        )
    finally:
        lc.sdk_check_expected_map = original_expected_map
        lc.sdk_check_expected_order = original_expected_order


def _current_android_sdk_preset_key(presets) -> str:
    """The user renames the live Android SDK preset (C-193 -> C-194); accept either name."""
    for key in ("C-194-Android", "C-193-Android"):
        if key in presets:
            return key
    return ""


def test_sdk_check_preset_contract() -> None:
    presets = lc._load_sdk_check_presets()
    c193_key = _current_android_sdk_preset_key(presets)
    _assert(c193_key, "C-193/C-194 Android SDK preset is missing")
    _assert("C-180-Android" in presets, "C-180 Android SDK preset is missing")
    _assert("C-180-iOS" in presets, "C-180 iOS SDK preset is missing")
    c193_android = presets[c193_key]
    c193_android_lines = c193_android.get("lines") or []
    _assert_equal(c193_android.get("platform"), "android", "C-193 Android preset platform changed")
    _assert_equal(len(c193_android_lines), 54, "C-193 Android preset line count changed")
    for required_line in (
        "AppLovin\t5.9.0\t13.6.4",
        "Chartboost\t5.10.0\t9.14.1",
        "Google (AdMob and Ad Manager)\t5.9.0\t25.5.0",
        "MAX / AppLovin - MAX\t\t13.6.4",
        "AudioMob\t10.2.3",
        "AppMetrica SDK\t\t8.5.1",
    ):
        _assert(required_line in c193_android_lines, f"C-193 Android preset entry is missing: {required_line}")
    for line in c193_android_lines[1:]:
        parsed = lc._parse_sdk_expected_line(line)
        _assert(parsed is not None, f"C-191 Android entry cannot be parsed: {line}")

    c192_ios = presets.get("C-192-iOS") or {}
    c192_ios_lines = c192_ios.get("lines") or []
    _assert_equal(c192_ios.get("platform"), "ios", "C-192 iOS preset platform changed")
    _assert_equal(len(c192_ios_lines), 55, "C-192 iOS preset line count changed")
    _assert_equal(c192_ios_lines[0], "Ads Network\tAdapter\tNative", "C-192 iOS preset header changed")
    for required_line in (
        "MAX / AppLovin\t\t13.6.4",
        "Yandex\tSkip\tSkip",
        "ironSource - MAX\t9.6.0.0.1",
        "MAX / AppLovin - MAX\t\t13.6.4",
        "Yandex - MAX\t8.5.0.1",
        "Voodoo - MAX\t3.17.1.1",
        "Voodoo\t5.5.0.0\t3.17.1",
        "Firebase Crashlytics\t\t12.18.0",
    ):
        _assert(required_line in c192_ios_lines, f"C-192 iOS preset entry is missing: {required_line}")
    for line in c192_ios_lines[1:]:
        parsed = lc._parse_sdk_expected_line(line)
        _assert(parsed is not None, f"C-192 iOS entry cannot be parsed: {line}")

    c192_bright = c192_ios.get("bright") or {}
    c192_bright_identifiers = c192_bright.get("skadnetwork_identifiers") or []
    _assert_equal(c192_bright.get("version"), "1.605.415", "C-192 iOS BrightData version changed")
    _assert_equal(len(c192_bright_identifiers), 290, "C-192 iOS Bright/SKAds preset identifier count changed")
    _assert_equal(c192_bright_identifiers[0], "22mmun2rn5.skadnetwork", "C-192 iOS Bright/SKAds first identifier changed")
    _assert_equal(c192_bright_identifiers[-1], "zq492l623r.skadnetwork", "C-192 iOS Bright/SKAds last identifier changed")
    _assert("6lz2ygh3q6.adattributionkit" in c192_bright_identifiers, "C-192 iOS AdAttributionKit identifier is missing")
    bright_compare = lc._compare_bright_skad_preset(
        "1.605.415",
        [c192_bright_identifiers[0], "extra-network.skadnetwork", c192_bright_identifiers[0]],
        preset_name="C-192-iOS",
        preset=c192_ios,
    )
    _assert_equal(bright_compare.get("passed_count"), 2, "Bright/SKAds compare must mark version and one identifier as PASSED")
    _assert_equal(bright_compare.get("total_count"), 291, "Bright/SKAds compare row count changed")
    _assert_equal(bright_compare.get("extra_identifiers"), ["extra-network.skadnetwork"], "Bright/SKAds extra identifier warning changed")
    _assert_equal(bright_compare["rows"][0], {"kind": "SKAdNetwork", "label": "extra-network.skadnetwork", "actual": "extra-network.skadnetwork",
                                              "expected": "NOT IN PRESET", "status": "STRANGE"}, "an identifier outside the preset must be listed as STRANGE")
    _assert_equal(sum(row["status"] == "STRANGE" for row in bright_compare["rows"]), 1, "each extra identifier is listed once")
    _assert(any(row.get("status") == "MISSING" for row in bright_compare.get("rows", [])), "Bright/SKAds compare must report missing identifiers")
    c180_ios_preset = presets["C-180-iOS"]
    _assert_equal(c180_ios_preset.get("platform"), "ios", "C-180 iOS preset platform changed")
    c180_ios_lines = c180_ios_preset.get("lines") or []
    _assert_equal(len(c180_ios_lines), 31, "C-180 iOS preset line count changed")
    _assert_equal(c180_ios_lines[0], "Ads Network\tAdapter\tSDK", "C-180 iOS preset header changed")
    _assert("ironSource\t9.4.2.1\t9.4.2" in c180_ios_lines, "C-180 iOS ironSource entry changed")
    _assert("Appsflyer\tremoved\tremoved" in c180_ios_lines, "C-180 iOS Appsflyer entry changed")
    _assert("Firebase Crashlytics\t\t12.15.0" in c180_ios_lines, "C-180 iOS Firebase Crashlytics entry changed")
    _assert(all("http://" not in line and "https://" not in line for line in c180_ios_lines), "C-180 iOS preset must not contain links")
    c180_preset = presets["C-180-Android"]
    _assert_equal(c180_preset.get("platform"), "android", "C-180 preset platform changed")
    c180_lines = c180_preset.get("lines") or []
    _assert_equal(len(c180_lines), 33, "C-180 preset line count changed")
    _assert_equal(c180_lines[0], "Ads Network\tAdapter\tNative", "C-180 preset header changed")
    _assert("Appsflyer\t\tRemoved" in c180_lines, "C-180 Appsflyer entry changed")
    _assert(not any(line.startswith("AdQuality\t") for line in c180_lines), "C-180 AdQuality entry must remain absent")
    _assert(all("http://" not in line and "https://" not in line for line in c180_lines), "C-180 preset must not contain links")
    for line in c180_lines[1:]:
        parsed = lc._parse_sdk_expected_line(line)
        _assert(parsed is not None, f"C-180 Android entry cannot be parsed: {line}")
    for line in c180_ios_lines[1:]:
        parsed = lc._parse_sdk_expected_line(line)
        _assert(parsed is not None, f"C-180 iOS entry cannot be parsed: {line}")

    source_text = (ROOT / "Log_checker.py").read_text(encoding="utf-8", errors="ignore")
    _assert("sdkCheckPresetPanel" in source_text, "SDK preset panel is missing")
    _assert("applySdkCheckPreset" in source_text, "SDK preset action is missing")
    _assert("/api/sdk-check-presets" in source_text, "remote SDK preset endpoint is missing")
    _assert("loadSdkCheckPresetsFromGit" in source_text, "SDK preset remote load action is missing")
    _assert("sdkCheckInput" in source_text, "manual SDK input fallback is missing")
    _assert(source_text.count('id="reloadSdkCheckPresetsBtn"') == 1, "SDK preset reload button must exist exactly once")
    _assert(source_text.count('id="reloadBrightSkadPresetsBtn"') == 1, "Bright/SKAds preset reload button must exist exactly once")
    _assert("clean_lines" in source_text and '"lines": clean_lines' in source_text, "empty SDK presets must remain valid")
    _assert('"skadnetwork_identifiers"' in source_text and "_compare_bright_skad_preset" in source_text, "Bright/SKAds preset comparison support is missing")
    _assert("_merge_local_bright_preset_data" not in source_text, "SDK preset loader must not merge stale local Bright/SKAds data")
    _assert("return presets, \"github\"" in source_text, "SDK preset loader must return the live Git payload")
    _assert('"Accept-Encoding": "identity"' in source_text, "SDK preset fetch must bypass stale compressed cache")
    _assert("def _fetch_sdk_check_presets(force_remote=False):" in source_text, "SDK preset force refresh support is missing")
    _assert("refresh_requested = request.args.get(\"refresh\"" in source_text, "SDK preset refresh query is missing")
    _assert("force_remote=refresh_requested" in source_text, "SDK preset endpoint must honor forced refresh")
    _assert("main/sdk_check_presets.json" in source_text, "SDK preset main fallback URL is missing")


def test_rendered_sdk_preset_javascript_contract() -> None:
    response = lc.app.test_client().get("/")
    _assert_equal(response.status_code, 200, "local UI route must render")
    html = response.get_data(as_text=True)
    expected_join = r"input.value = lines.join('\n');"
    broken_join = "input.value = lines.join('" + "\n" + "');"
    _assert(expected_join in html, "rendered SDK preset JavaScript must keep the newline escape")
    _assert(broken_join not in html, "rendered SDK preset JavaScript contains a literal newline inside a string")
    _assert(
        html.index('id="sdkCheckPresetPanel"') < html.index('id="startSdkCheckBtn"'),
        "SDK preset selector must remain above Start Checking",
    )
    _assert('id="reloadSdkCheckPresetsBtn"' in html, "rendered SDK preset reload button is missing")
    _assert("expected: 'NOT IN PRESET', status: 'STRANGE'" in html and "rows: strangeRows.concat(rows)" in html,
            "the Bright/SKAds table must list identifiers outside the preset as STRANGE")
    _assert('id="brightSkadNotPassedOnly" type="checkbox"' in html
            and "rows.filter(row => String(row.status || 'MISSING').toUpperCase() !== 'PASSED')" in html,
            "Bright/SKAds must be able to show only the rows that did not pass")
    _assert('id="brightSkadCompareScroll"' in html and "max-h-[32rem]" not in html
            and "#brightSkadCompareScroll { flex: 1 1 0; min-height: 0; overflow: auto; }" in html,
            "the Bright/SKAds comparison must fill the window instead of a fixed height")
    _assert('id="reloadBrightSkadPresetsBtn"' in html, "rendered Bright/SKAds preset reload button is missing")
    _assert("loadSdkCheckPresetsFromGit();" in html, "SDK presets must reload when the app UI starts")
    _assert("loadSdkCheckPresetsFromGit(true);" in html, "preset Reload button must force a fresh GitHub request")
    _assert("refreshQuery = force ? '&refresh=1'" in html, "SDK preset Reload must request a remote refresh")
    _assert("reloadSdkCheckPresetsBtn" in html and "loadSdkCheckPresetsFromGit" in html, "reload button handler is missing")
    _assert("reloadBrightSkadPresetsBtn" in html and "Reloading..." in html, "Bright/SKAds reload button handler is missing")


def test_default_ad_event_contract() -> None:
    normal_events = {
        "interstitial": [
            "ad_load",
            "ad_load_failed",
            "ad_load_succeeded",
            "ad_ready",
            "ad_not_ready",
            "ad_impression",
            "ad_show_succeeded",
            "ad_show_failed",
            "ad_clicked",
            "ad_closed",
        ],
        "rewarded": [
            "ad_load",
            "ad_load_failed",
            "ad_load_succeeded",
            "ad_ready",
            "ad_not_ready",
            "ad_impression",
            "ad_show_succeeded",
            "ad_show_failed",
            "ad_clicked",
            "ad_closed",
            "ad_rewarded",
        ],
        "banner": [
            "ad_load",
            "ad_load_failed",
            "ad_load_succeeded",
            "ad_impression",
            "ad_show_succeeded",
            "ad_show_failed",
            "ad_clicked",
        ],
        "mrec": [
            "ad_load",
            "ad_load_failed",
            "ad_load_succeeded",
            "ad_impression",
            "ad_show_succeeded",
            "ad_show_failed",
            "ad_clicked",
        ],
    }
    simple_events = {
        "audioads": {
            "odeeo": [
                "ad_load_succeeded",
                "ad_ready",
                "ad_not_ready",
                "ad_impression",
                "ad_show_succeeded",
                "ad_show_failed",
                "ad_clicked",
                "ad_closed",
                "ad_rewarded",
            ],
            "audiomob": [
                "ad_load",
                "ad_load_failed",
                "ad_impression",
                "ad_show_succeeded",
                "ad_show_failed",
                "ad_clicked",
            ],
        },
        "inplayads": {
            "adverty": ["ad_impression", "ad_show_succeeded", "ad_clicked"],
            "gadsme": ["ad_load_failed", "ad_load_succeeded", "ad_impression", "ad_show_succeeded", "ad_clicked"],
        },
    }

    workbook = Workbook()
    workbook.active.title = "events"

    def add_normal_sheet(provider: str, platform_value=None) -> None:
        worksheet = workbook.create_sheet(provider)
        platform_value = platform_value or provider
        for column, ad_format in zip((2, 6, 10, 14), lc.DEFAULT_AD_EVENT_FORMATS):
            worksheet.merge_cells(
                start_row=2,
                start_column=column,
                end_row=2,
                end_column=column + 2,
            )
            worksheet.cell(2, column).value = lc.DEFAULT_AD_EVENT_FORMAT_LABELS[ad_format]
            row = 3
            for event_name in normal_events[ad_format]:
                worksheet.cell(row, column).value = event_name
                worksheet.cell(row + 1, column + 1).value = "ad_platform"
                worksheet.cell(row + 1, column + 2).value = platform_value
                worksheet.cell(row + 2, column + 1).value = "ad_format"
                worksheet.cell(row + 2, column + 2).value = ad_format
                row += 3

    add_normal_sheet("Ironsource", "ironsource")
    add_normal_sheet("MAX", "max")
    add_normal_sheet("Cloudx")
    add_normal_sheet("Ascendx")

    def add_simple_sheet(category: str) -> None:
        worksheet = workbook.create_sheet(lc.DEFAULT_AD_EVENT_SIMPLE_CATEGORY_LABELS[category])
        for column, provider in zip((2, 6), lc.DEFAULT_AD_EVENT_SIMPLE_PROVIDERS[category]):
            worksheet.merge_cells(
                start_row=2,
                start_column=column,
                end_row=2,
                end_column=column + 2,
            )
            worksheet.cell(2, column).value = provider
            row = 3
            for event_name in simple_events[category][provider]:
                worksheet.cell(row, column).value = event_name
                worksheet.cell(row + 1, column + 1).value = "ad_platform"
                worksheet.cell(row + 1, column + 2).value = provider
                worksheet.cell(row + 2, column + 1).value = "ad_format"
                worksheet.cell(row + 2, column + 2).value = "audio_rewarded" if category == "audioads" else "in_play"
                row += 3

    add_simple_sheet("audioads")
    add_simple_sheet("inplayads")

    parsed_normal = lc._read_default_ad_event_config(workbook)
    expected_normal = {
        ad_format: {
            provider: list(normal_events[ad_format])
            for provider in lc.DEFAULT_AD_EVENT_PROVIDERS
        }
        for ad_format in lc.DEFAULT_AD_EVENT_FORMATS
    }
    _assert_equal(parsed_normal, expected_normal, "normal Default Ad Event sheets parsed incorrectly")
    parsed_simple = lc._read_default_ad_event_simple_config(workbook)
    _assert_equal(parsed_simple, simple_events, "AudioAds/InplayAds sheets parsed incorrectly")

    empty_workbook = Workbook()
    empty_workbook.active.title = "events"
    empty_normal = lc._read_default_ad_event_config(empty_workbook)
    empty_simple = lc._read_default_ad_event_simple_config(empty_workbook)
    _assert(
        not any(event_names for providers in empty_normal.values() for event_names in providers.values()),
        "missing provider sheets must not create normal ad-event rows",
    )
    _assert(
        not any(event_names for providers in empty_simple.values() for event_names in providers.values()),
        "missing AudioAds/InplayAds sheets must not create simple ad-event rows",
    )

    original_config = lc.default_ad_event_config
    original_simple_config = lc.default_ad_event_simple_config
    original_hits = set(lc.default_ad_event_hits)
    original_simple_hits = set(lc.default_ad_event_simple_hits)
    original_clients = set(lc.default_ad_event_clients)
    original_paused = lc.is_paused
    original_emit = lc.socketio.emit
    emitted = []
    try:
        lc.default_ad_event_config = parsed_normal
        lc.default_ad_event_simple_config = parsed_simple
        lc.default_ad_event_hits.clear()
        lc.default_ad_event_simple_hits.clear()
        lc.default_ad_event_clients.clear()
        lc.default_ad_event_clients.add("harness-client")
        lc.is_paused = False
        lc.socketio.emit = lambda event, payload: emitted.append((event, payload))

        line = (
            'Unity : TrackingService->Track: '
            '{"eventName":"ad_impression","e":{"ad_platform":"max","ad_format":"Rewarded"}}'
        )
        event_name, actual_params, _json_string = lc.find_and_parse_event(line)
        _assert_equal(event_name, "ad_impression", "generic ad event was not parsed")
        _assert_equal(
            actual_params,
            {"ad_platform": "max", "ad_format": "Rewarded"},
            "generic ad event parameters were not parsed",
        )
        lc._record_default_ad_event_hit(event_name, actual_params, "device-normal")
        lc._record_default_ad_event_hit(
            "ad_clicked",
            {"ad_platform": "Audiomob", "ad_format": "audio_skippable"},
            "device-simple",
        )
        lc._record_default_ad_event_hit(
            "ad_rewarded",
            {"ad_platform": "Cloudx", "ad_format": "rewarded"},
            "device-hidden-provider",
        )

        payload = lc._default_ad_event_payload()
        _assert_equal(
            payload["hits"],
            [{
                "device_id": "device-normal",
                "provider": "max",
                "ad_format": "rewarded",
                "event_name": "ad_impression",
            }],
            "MAX ad-event match did not use max ad_platform and ad_format",
        )
        _assert(
            not any(hit.get("provider") in {"cloudx", "ascendx"} for hit in payload["hits"]),
            "temporarily hidden providers must not create visible coverage hits",
        )
        _assert_equal(
            payload["simple_hits"],
            [{
                "device_id": "device-simple",
                "category": "audioads",
                "provider": "audiomob",
                "event_name": "ad_clicked",
            }],
            "simple ad-event match did not use ad_platform-only matching",
        )
        _assert_equal(len(emitted), 2, "only matching ad events should emit coverage updates")

        catalog = lc._default_ad_event_catalog_payload()
        _assert_equal(
            [provider["key"] for provider in catalog["providers"]],
            ["ironsource", "max"],
            "Default Ad Events must expose Ironsource and MAX only",
        )
        _assert_equal(
            [provider["label"] for provider in catalog["providers"]],
            ["Ironsource", "MAX"],
            "Default Ad Events provider labels changed",
        )

        rendered = lc.app.test_client().get("/")
        _assert_equal(rendered.status_code, 200, "Default Ad Events UI route must render")
        html = rendered.get_data(as_text=True)
        for marker in (
            ">Default Ad Events</button>",
            "defaultAdEventMatrix",
            "defaultAdEventHitKey",
            "defaultAdEventSimpleHitKey",
            "Odeeo",
            "Audiomob",
            "Adverty",
            "Gadsme",
            "MAX",
            "Simple providers are intentionally rendered as separate blocks",
        ):
            _assert(marker in html, f"Default Ad Events UI contract is missing: {marker}")
    finally:
        lc.default_ad_event_config = original_config
        lc.default_ad_event_simple_config = original_simple_config
        lc.default_ad_event_hits.clear()
        lc.default_ad_event_hits.update(original_hits)
        lc.default_ad_event_simple_hits.clear()
        lc.default_ad_event_simple_hits.update(original_simple_hits)
        lc.default_ad_event_clients.clear()
        lc.default_ad_event_clients.update(original_clients)
        lc.is_paused = original_paused
        lc.socketio.emit = original_emit


def test_default_ad_event_leader_is_banner() -> None:
    """Default Ad Events: ad_format "leader" (and "Banner") both count as Banner."""
    for value in ("banner", "Banner", "leader", "Leader", "LEADER"):
        _assert_equal(lc._normalize_default_ad_event_format(value), "banner", f"{value!r} must count as Banner")
    _assert_equal(lc._normalize_default_ad_event_format("mrec"), "mrec", "MREC must stay MREC")
    _assert_equal(lc._normalize_default_ad_event_format("leaderboard"), "", "only the names banner and leader are Banner")
    original = (lc.default_ad_event_config, set(lc.default_ad_event_hits), lc.is_paused, lc.socketio.emit)
    try:
        config = lc._new_default_ad_event_config()
        config["banner"]["max"] = ["ad_impression"]
        lc.default_ad_event_config = config
        lc.default_ad_event_hits.clear()
        lc.is_paused = False
        lc.socketio.emit = lambda *a, **k: None
        lc._record_default_ad_event_hit("ad_impression", {"ad_platform": "max", "ad_format": "leader"}, "dev-leader")
        lc._record_default_ad_event_hit("ad_impression", {"ad_platform": "max", "ad_format": "banner"}, "dev-banner")
        _assert_equal(sorted(lc.default_ad_event_hits), [("dev-banner", "max", "banner", "ad_impression"),
                                                         ("dev-leader", "max", "banner", "ad_impression")],
                      "a leader ad event must tick the Banner row like banner")
    finally:
        lc.default_ad_event_config = original[0]
        lc.default_ad_event_hits.clear()
        lc.default_ad_event_hits.update(original[1])
        lc.is_paused = original[2]
        lc.socketio.emit = original[3]


def test_ios_default_ad_event_tracking_record() -> None:
    original_config = lc.default_ad_event_config
    original_simple_config = lc.default_ad_event_simple_config
    original_hits = set(lc.default_ad_event_hits)
    original_simple_hits = set(lc.default_ad_event_simple_hits)
    original_clients = set(lc.default_ad_event_clients)
    original_paused = lc.is_paused
    original_emit = lc.socketio.emit
    emitted = []
    try:
        lc.default_ad_event_config = lc._new_default_ad_event_config()
        lc.default_ad_event_config["interstitial"]["max"] = ["ad_load"]
        lc.default_ad_event_simple_config = lc._new_default_ad_event_simple_config()
        lc.default_ad_event_hits.clear()
        lc.default_ad_event_simple_hits.clear()
        lc.default_ad_event_clients.clear()
        lc.is_paused = False
        lc.socketio.emit = lambda event, payload: emitted.append((event, payload))

        line = (
            "Sep 21 13:54:01 iPhone-11-pro PixelArt(UnityFramework)[1639] <Notice>: "
            '[Tracking] TrackingService->Track: '
            '{"EventName":"ad_load","params":{"ad_platform":"max",'
            '"ad_format":"interstitial","ad_unit_id":"5a0e30d201088d93",'
            '"ad_placement_name":"null","ab_test_ironsource":"null",'
            '"ab_test_firebase":"null","audience_name":"default",'
            '"event_time":1789973641848,"session_id":1789973631660,'
            '"first_open_time":1789973631667,"session_count":1,'
            '"game_start_count":0,"level":-1,"map":1,"mode_game":"null",'
            '"level_design":"a"}}'
        )
        event_name, actual_params, _json_string = lc.find_and_parse_event(line)
        _assert_equal(event_name, "ad_load", "iOS TrackingService event name was not parsed")
        _assert_equal(actual_params["ad_platform"], "max", "iOS ad platform was not parsed")
        _assert_equal(actual_params["ad_format"], "interstitial", "iOS ad format was not parsed")

        # Coverage must not depend on the Default Ad Events tab being open when
        # the device emits the event.
        lc._record_default_ad_event_hit(event_name, actual_params, "ios-device")
        _assert_equal(
            lc._default_ad_event_payload()["hits"],
            [{
                "device_id": "ios-device",
                "provider": "max",
                "ad_format": "interstitial",
                "event_name": "ad_load",
            }],
            "iOS TrackingService ad_load did not create MAX coverage",
        )
        _assert_equal(len(emitted), 1, "iOS default ad-event coverage update was not emitted")
    finally:
        lc.default_ad_event_config = original_config
        lc.default_ad_event_simple_config = original_simple_config
        lc.default_ad_event_hits.clear()
        lc.default_ad_event_hits.update(original_hits)
        lc.default_ad_event_simple_hits.clear()
        lc.default_ad_event_simple_hits.update(original_simple_hits)
        lc.default_ad_event_clients.clear()
        lc.default_ad_event_clients.update(original_clients)
        lc.is_paused = original_paused
        lc.socketio.emit = original_emit


def test_exact_duplicate_record_dedup_across_ios_tabs() -> None:
    """An identical iOS source record must produce one row per tab cache."""
    original_platform = lc.active_platform
    original_paused = lc.is_paused
    original_validator_active = lc.validator_active
    original_target = lc.target_package_name
    original_session = lc.active_package_log_session_id
    original_emit = lc.socketio.emit
    original_callback_rows = list(lc.callback_ad_logs)
    original_validator_rows = list(lc.validator_results)
    original_specific_rows = list(lc.event_log_cache)
    original_adrevenue_rows = list(lc.adrevenue_logs)
    original_price_rows = list(lc.price_rotation_logs)
    original_package_rows = list(lc.package_log_cache)
    original_dedup_seen = {name: set(values) for name, values in lc.record_dedup_seen.items()}
    original_dedup_order = {name: list(values) for name, values in lc.record_dedup_order.items()}
    try:
        lc.active_platform = "ios"
        lc.is_paused = False
        lc.validator_active = True
        lc.target_package_name = "PixelArt"
        lc.active_package_log_session_id = None
        lc.callback_ad_logs.clear()
        lc.validator_results.clear()
        lc.event_log_cache.clear()
        lc.adrevenue_logs.clear()
        lc.price_rotation_logs.clear()
        lc.package_log_cache.clear()
        lc._clear_record_dedup()
        lc.socketio.emit = lambda *_args, **_kwargs: None

        line = (
            "Sep 21 13:54:01 iPhone-11-pro PixelArt(UnityFramework)[1639] <Notice>: "
            '[Tracking] TrackingService->Track: {"EventName":"ad_load",'
            '"params":{"ad_platform":"max","ad_format":"interstitial"}}'
        )
        event_name, params, json_string = lc.find_and_parse_event(line)
        lc.process_callback_and_ad_event_log(line, "ios-device", event_name, params, json_string)
        lc.process_callback_and_ad_event_log(line, "ios-device", event_name, params, json_string)
        _assert_equal(len(lc.callback_ad_logs), 1, "duplicate iOS callback/ad event row was stored")

        lc.process_event_validator_log(event_name, params, json_string, line, "ios-device")
        lc.process_event_validator_log(event_name, params, json_string, line, "ios-device")
        _assert_equal(len(lc.validator_results), 1, "duplicate iOS validator row was stored")

        lc.cache_specific_event_log(event_name, params, json_string, line, "ios-device")
        lc.cache_specific_event_log(event_name, params, json_string, line, "ios-device")
        _assert_equal(len(lc.event_log_cache), 1, "duplicate iOS specific-event row was stored")

        lc._append_package_log_row("ios-device", line)
        lc._begin_package_log_stream("ios-device")
        lc._append_package_log_row("ios-device", line)
        _assert_equal(len(lc.package_log_cache), 1, "a line replayed after a reconnect was stored again")

        # Two equal events in one second are two rows; one line never gives two,
        # and a reconnect that replays both adds nothing.
        tables = {"callback": lc.callback_ad_logs, "validator": lc.validator_results, "specific": lc.event_log_cache}
        for rows in tables.values():
            rows.clear()
        lc._clear_record_dedup()
        lc.incomplete_ios_event_logs.clear()
        for connection in range(2):
            lc._begin_package_log_stream("ios-device")
            lc._process_ios_runtime_line(line, "ios-device")
            lc._process_ios_runtime_line("Sep 21 13:54:01 iPhone-11-pro PixelArt(UnityFramework)[1639] <Notice>: other", "ios-device")
            lc._process_ios_runtime_line(line, "ios-device")
            lc._process_ios_runtime_line("Sep 21 13:54:02 iPhone-11-pro PixelArt(UnityFramework)[1639] <Notice>: other", "ios-device")
            _assert_equal({name: [row.get("repeat", 1) for row in rows] for name, rows in tables.items()},
                          {name: [1, 2] for name in tables}, f"equal iOS events, connection {connection + 1}")
        row = lc._build_specific_result(lc.event_log_cache[-1])
        _assert_equal(row and row.get("repeat"), 2, "the Specific row tells the browser it is a second event")
        lc._clear_record_dedup()

        # LevelPlay on iOS: the same text several times in one second, one per network.
        head = "Dec 23 16:04:01 iPhone-12 PixelArt(UnityFramework)[995] <Notice>: IntegrationHelper "
        block = [head + text for name, sdk in (("Ogury", "5.4.0"), ("Verve", "3.10.1"), ("Voodoo", "4.31.1")) for text in (
            f"--------------- {name} --------------", "Adapter VERIFIED", f"SDK - Version {sdk} - VERIFIED",
            "Adapter - Version 5.10.0 - VERIFIED")]
        lc.package_log_cache.clear()
        for connection in range(2):  # the second connection replays everything
            lc._begin_package_log_stream("ios-device")
            lc.active_ios_package_log_stream_modes.pop("ios-device", None)
            lc.active_ios_package_log_buffers.pop("ios-device", None)
            for text in block + ["Dec 23 16:04:02 iPhone-12 PixelArt(UnityFramework)[995] <Notice>: end"]:
                lc.process_ios_package_log_stream_chunk("ios-device", text + "\n")
            _assert_equal([row["log"] for row in lc.package_log_cache], block,
                          "Package Log must keep every line of the device log, in order, once")
        lc.active_ios_package_log_stream_modes.pop("ios-device", None)
        lc.active_ios_package_log_buffers.pop("ios-device", None)
    finally:
        lc.active_platform = original_platform
        lc.is_paused = original_paused
        lc.validator_active = original_validator_active
        lc.target_package_name = original_target
        lc.active_package_log_session_id = original_session
        lc.callback_ad_logs.clear()
        lc.callback_ad_logs.extend(original_callback_rows)
        lc.validator_results.clear()
        lc.validator_results.extend(original_validator_rows)
        lc.event_log_cache.clear()
        lc.event_log_cache.extend(original_specific_rows)
        lc.adrevenue_logs.clear()
        lc.adrevenue_logs.extend(original_adrevenue_rows)
        lc.price_rotation_logs.clear()
        lc.price_rotation_logs.extend(original_price_rows)
        lc.package_log_cache.clear()
        lc.package_log_cache.extend(original_package_rows)
        lc._clear_record_dedup()
        for name, values in original_dedup_seen.items():
            lc.record_dedup_seen[name].update(values)
            lc.record_dedup_order[name].extend(original_dedup_order[name])
        lc.socketio.emit = original_emit


def test_installation_id_copy_contract() -> None:
    for source_path in (ROOT / "Log_checker.py",):
        source_text = source_path.read_text(encoding="utf-8", errors="ignore")
        _assert("async function copyTextToClipboard(text)" in source_text, f"copy helper missing in {source_path}")
        _assert("await navigator.clipboard.writeText(value);" in source_text, f"Clipboard API path missing in {source_path}")
        _assert("document.execCommand('copy')" in source_text, f"Windows clipboard fallback missing in {source_path}")
        _assert(
            "if (!await copyTextToClipboard(installationId))" in source_text,
            f"Installation ID button is not using the cross-platform copy helper in {source_path}",
        )
        _assert(
            "await navigator.clipboard.writeText(installationId);" not in source_text,
            f"Installation ID button still bypasses the cross-platform copy helper in {source_path}",
        )
        _assert(
            'id="installationIdValue" type="text" readonly' in source_text,
            f"Installation ID must be exposed as a selectable readonly text field in {source_path}",
        )
        _assert(
            "installationIdValueEl.value = installationId;" in source_text,
            f"Installation ID text field is not updated through its value in {source_path}",
        )
        _assert(
            "installationIdValueEl.select();" in source_text,
            f"Installation ID text field does not select its value on focus in {source_path}",
        )
        _assert(
            ".installation-id-value" in source_text and "user-select: text !important" in source_text,
            f"Installation ID text field is not explicitly selectable in {source_path}",
        )

    rendered = lc.app.test_client().get("/").get_data(as_text=True)
    _assert("async function copyTextToClipboard(text)" in rendered, "rendered copy helper is missing")
    _assert("document.execCommand('copy')" in rendered, "rendered Windows clipboard fallback is missing")
    _assert('id="installationIdValue" type="text" readonly' in rendered, "rendered Installation ID field is not selectable")
    _assert("id=\"clearUpdateCacheBtn\"" not in rendered, "Clear Cache button must stay removed from the release UI")


def test_sdk_failed_groups_sort_first() -> None:
    groups = [
        [{"status": "PASSED"}, {"status": "PASSED"}],
        [{"status": "FAILED"}],
        [{"status": "FOUND"}],
        [{"status": "PASSED"}, {"status": "FAILED"}],
    ]
    ordered = sorted(groups, key=lc._sdk_result_group_sort_key)
    _assert(ordered[0][0]["status"] == "FAILED", "failed SDK group must be first")
    _assert(ordered[1][1]["status"] == "FAILED", "mixed failed SDK group must remain before passed groups")
    _assert(ordered[-1][0]["status"] == "FOUND", "found-only SDK group must remain after passed groups")
    _assert_equal(lc._sdk_result_status("", "1.18.3.0"), "FAILED", "missing actual with expected version must fail")
    _assert_equal(lc._sdk_result_status("", ""), "NOT_FOUND", "empty expected version must be not found")
    _assert_equal(lc._sdk_result_status("NOT FOUND", "Removed"), "PASSED", "removed SDK with missing actual must pass")
    _assert_equal(lc._sdk_result_status("MISSING", "Removed"), "PASSED", "removed SDK with missing marker must pass")


def test_release_build_marker() -> None:
    text = (ROOT / "Log_checker.py").read_text(encoding="utf-8", errors="ignore")
    marker = f"v{RELEASE_SOURCE_SERIES}({RELEASE_SOURCE_CODE})"
    _assert(f'APP_VERSION = "{RELEASE_SOURCE_SERIES}"' in text and f"APP_BUILD = {RELEASE_SOURCE_BUILD}\n" in text
            and f'APP_UPDATE_MARKER = "{marker}"' in text, f"Log_checker.py must be prepared for {marker}")
    _assert(f"v{RELEASE_SOURCE_SERIES} ({RELEASE_SOURCE_BUILD})" in text, "the visible version label is missing")
    # The installed launcher reads only the first 200 kB and takes the largest marker.
    markers = re.findall(r"v\d+\.\d+\.\d+\((\d+)\)", text)
    _assert_equal(markers, [str(RELEASE_SOURCE_CODE)], "the update marker must be the only vX.Y.Z(N) text")
    _assert(text.index(marker) < 200000, "the update marker must stay in the first 200 kB the launcher reads")
    _assert(RELEASE_SOURCE_CODE > 99, "the update code must stay above every 2.5.0 build")


def test_preset_revert_protection_contract() -> None:
    script = (ROOT / "tools" / "backup_latest.sh").read_text(encoding="utf-8", errors="ignore")
    policy = (ROOT / "BACKUP_POLICY.md").read_text(encoding="utf-8", errors="ignore")
    protected_paths = (
        "sdk_check_presets.json",
        "package_log_presets.json",
        "services_checker/apk_check_presets.json",
        "services_checker/gradle_check_presets.json",
        "services_checker/gradle_lib_mapping.json",
        "services_checker/podfile_check_presets.json",
        "services_checker/podfile_lib_mapping.json",
        "services_checker/manifest_check_presets.json",
        "services_checker/dependencies_check_presets.json",
        "services_checker/dependencies_lib_mapping.json",
        "services_checker/dependencies_ios_check_presets.json",
        "services_checker/dependencies_ios_lib_mapping.json",
        "services_checker/dependencies_ios_report_mapping.json",
        "shared_device_names.json",
    )
    snapshot_index = script.index("snapshot_protected_presets")
    reset_index = script.index('git reset --hard "$commit"')
    restore_index = script.index("restore_protected_presets", reset_index)
    _assert(snapshot_index < reset_index < restore_index, "preset files must be restored after an app-code revert")
    for path in protected_paths:
        _assert(path in script, f"revert protection is missing for {path}")
        _assert(path in policy, f"preset policy is missing for {path}")


def test_rewarded_bidding_filter_contract() -> None:
    """Package Log quick filters: separate Android/iOS lists, each filter = Tag / Message 1 / Message 2 boxes."""
    source_text = (ROOT / "Log_checker.py").read_text(encoding="utf-8", errors="ignore")
    expected_names = ["Integrationhelper", "Appmetrica", "Adjust", "Mediation", "Applovinsdk", "Event tracking", "Ads Event"]
    for platform in ("android", "ios"):
        defaults = lc.DEFAULT_PACKAGE_QUICK_FILTERS[platform]
        _assert_equal([f["name"] for f in defaults], expected_names, f"{platform} default quick filters changed")
        bidding = next(f for f in defaults if f["id"] == "bidding")
        _assert_equal((bidding["tag"], bidding["message1"], bidding["message2"]), ("", "[ad,", ""), f"{platform} Mediation must be Message 1 [ad, only")
        ads = next(f for f in defaults if f["id"] == "ads_event")
        _assert_equal((ads["tag"], ads["message1"], ads["message2"]), ("", "TrackingService->Track:", '"EventName":"ad'), f"{platform} Ads Event default is wrong")
        tracking = next(f for f in defaults if f["id"] == "event_tracking")
        _assert_equal((tracking["message1"], tracking["message2"]), ("TrackingService->Track:", '"EventName":"'), f"{platform} Event tracking default is wrong")
        _assert(not lc._validate_package_quick_filters([dict(f) for f in defaults], platform)[1], f"{platform} defaults must pass validation")
        applovin = next(f for f in defaults if f["id"] == "applovinsdk")
        _assert_equal((applovin["tag"], applovin["message1"]), ("", "applovinsdk"), f"{platform} Applovinsdk must search the whole log")
    _assert(all(f["tag"] == "" for f in lc.DEFAULT_PACKAGE_QUICK_FILTERS["ios"]), "iOS defaults must not use the tag")
    _assert_equal(next(f for f in lc.DEFAULT_PACKAGE_QUICK_FILTERS["android"] if f["id"] == "adjust")["tag"], "adjust", "Android Adjust must filter by tag")
    _assert_equal(next(f for f in lc.DEFAULT_PACKAGE_QUICK_FILTERS["ios"] if f["id"] == "adjust")["message1"], "adjust]", "iOS Adjust must search adjust]")
    _assert(source_text.count('value="rewardedcap"') == 1, "RewardedCap filter must exist exactly once")
    _assert("case_sensitive" not in source_text and "caseSensitive" not in source_text, "quick filters have no case-sensitive option")
    for needle in (
        'id="packageQuickFilterList"', 'id="editPackageQuickFiltersBtn"', 'id="packageQuickFilterEditor"', 'id="packageHistoryQuickFilter"',
        'id="packageQuickFilterEditorPlatform"', 'class="qf-tag-col',
        'id="exportPackageQuickFiltersBtn"', 'id="importPackageQuickFiltersBtn"', 'id="packageQuickFilterImportInput"',
        "fetch('/api/package-quick-filters/export'", "fetch('/api/package-quick-filters/import'",
        'mb-1">Filter 1:</label>', 'mb-1">Filter 2:</label>', 'border-b">Filter 1</th>', 'border-b">Filter 2</th>',
        "var packageQuickFilters = {{ package_quick_filters|tojson }};",
        "return (packageQuickFilters && packageQuickFilters[quickFilterPlatform()]) || [];",
        "if (quick.tag && !tagHaystack.includes(quick.tag)) return false;",
        "if (quick.terms.some(term => !logHaystack.includes(term))) return false;",
        "const norm = text => String(text || '').trim().toLowerCase();",
        "state.filterText && !logHaystack.includes(state.filterText)",
        "state.filterText2 && !logHaystack.includes(state.filterText2)",
        "body: JSON.stringify({ platform, filters }),",
        "qf: quickId,", "qf: filteredOnly ? quickId : '',",
        "document.getElementById('packageHistoryQuickFilter').value = quickId;",
        "['packageTagFilterInput', 'packageFilterInput', 'packageFilterInput2', 'packageFilterInput3'].forEach(id => {",
        "['packageHistoryFilterInput', 'packageHistoryFilterInput2', 'packageHistoryFilterInput3', 'packageHistoryFilterInput4'].forEach(id => {",
        'id="packageFilterInput3"', 'mb-1">Filter 3:</label>', 'id="packageHistoryFilterInput4"', 'border-b">Filter 3</th>',
        "state.filterText3 && !logHaystack.includes(state.filterText3)",
        "q4: keyword3,", "q4: filteredOnly ? keyword3 : '',",
        "document.getElementById('packageHistoryFilterInput4').value = message3;",
        'data-field="message3"',
    ):
        _assert(needle in source_text, f"quick filter contract missing: {needle}")


def test_package_log_switch_project_keeps_session() -> None:
    """Switching project in the Stream window = Stop + Start: the old session is closed and kept, a new one starts."""
    source_text = (ROOT / "Log_checker.py").read_text(encoding="utf-8", errors="ignore")
    for needle in (
        'id="packageStreamProjectSelect"',
        "function switchPackageStreamProject(pkg)",
        "if (!pkg || pkg === packageStreamTarget) return;",
        "socket.emit('start_package_log', {package_id: pkg});",
        "packageStreamTarget = payload.package_id || '';",
    ):
        _assert(needle in source_text, f"project switcher contract missing: {needle}")
    with _TempPackageDb() as db:
        lc._init_package_log_db()
        client = lc.socketio.test_client(lc.app)
        try:
            client.get_received()
            client.emit("start_package_log", {"package_id": "com.first.app"})
            first_session = lc.active_package_log_session_id
            client.emit("start_package_log", {"package_id": "com.second.app"})
            second_session = lc.active_package_log_session_id
            resets = [msg["args"][0] for msg in client.get_received() if msg["name"] == "package_log_reset"]
            _assert_equal([r["package_id"] for r in resets], ["com.first.app", "com.second.app"], "each start must announce its project")
            _assert(first_session and second_session and first_session != second_session, "switching must open a new session")
            _assert_equal(lc.target_package_name, "com.second.app", "the new project must be captured")
            conn = db.connect()
            rows = {row[0]: (row[1], row[2]) for row in conn.execute("SELECT id, package_id, status FROM package_log_sessions")}
            conn.close()
            _assert_equal(rows[first_session], ("com.first.app", "stopped"), "the previous project's session must be closed and kept")
            _assert_equal(rows[second_session], ("com.second.app", "running"), "the new project's session must be running")
            client.emit("start_package_log", {"package_id": ""})
        finally:
            client.disconnect()
            lc.target_package_name = ""
            lc.active_package_log_session_id = None


def test_package_history_split_by_platform() -> None:
    """Recorded Logs list Android and iOS sessions separately and filter each with its own quick filters."""
    source_text = (ROOT / "Log_checker.py").read_text(encoding="utf-8", errors="ignore")
    for needle in (
        'id="packageHistoryPlatformSwitch"',
        "fetch(`/api/package-log/sessions?limit=500&platform=${packageHistoryPlatform}`)",
        "qp: packageHistoryPlatform,",
        "historyQuickFilters().find(f => f.id === quickId)",
        "logDetailModal.style.zIndex = '80';",
    ):
        _assert(needle in source_text, f"Recorded platform split contract missing: {needle}")
    _assert("packageQuickFilters.find(" not in source_text, "packageQuickFilters is per platform; .find on it throws")
    original_data_dir = os.environ.get("EVENTINSPECTOR_DATA_DIR")
    original_presets = lc._load_package_log_presets
    original_platform = lc.active_platform
    with tempfile.TemporaryDirectory() as temp_dir, _TempPackageDb() as db:
        os.environ["EVENTINSPECTOR_DATA_DIR"] = temp_dir
        lc._load_package_log_presets = lambda: [{"code": "NG", "android": {"id": "com.indiez.nonogram"}, "ios": {"id": "PixelArt"}}]
        try:
            lc._init_package_log_db()
            conn = db.connect()
            columns = {row[1] for row in conn.execute("PRAGMA table_info(package_log_sessions)")}
            _assert("platform" in columns, "sessions need a platform column")
            # Sessions from before the column: resolved from the package id.
            old_android = conn.execute("INSERT INTO package_log_sessions (package_id, started_at, status) VALUES ('com.indiez.nonogram', 1, 'stopped')").lastrowid
            old_ios = conn.execute("INSERT INTO package_log_sessions (package_id, started_at, status) VALUES ('PixelArt', 2, 'stopped')").lastrowid
            old_unknown_ios = conn.execute("INSERT INTO package_log_sessions (package_id, started_at, status) VALUES ('SomeBundle', 3, 'stopped')").lastrowid
            for sid, tag, message in ((old_android, "Adjust", "event tracked"), (old_ios, "", "[Adjust]: event tracked")):
                conn.execute(
                    "INSERT INTO package_log_entries (session_id, created_at, time_display, device_id, device_name, level, tag, message, raw_log) VALUES (?, 1, 't', 'd', 'Dev', 'I', ?, ?, ?)",
                    (sid, tag, message, f"t I {tag}: {message}"),
                )
            conn.commit()
            conn.close()
            lc.active_platform = "ios"
            new_ios = lc._start_package_log_session("TrainIdle")
            lc._finish_package_log_session(new_ios)
            lc.active_platform = "android"
            new_android = lc._start_package_log_session("com.indiez.train.miner")
            lc._finish_package_log_session(new_android)
            client = lc.app.test_client()

            def ids(platform):
                data = client.get(f"/api/package-log/sessions?platform={platform}").get_json()
                _assert(data["ok"], f"sessions API failed for {platform}")
                _assert(all(s["platform"] == platform for s in data["sessions"]), f"{platform} list holds another platform")
                _assert_equal(data["total"], len(data["sessions"]), f"{platform} total must count only that platform")
                return sorted(s["id"] for s in data["sessions"])

            _assert_equal(ids("android"), sorted([old_android, new_android]), "Android sessions are wrong")
            _assert_equal(ids("ios"), sorted([old_ios, old_unknown_ios, new_ios]), "iOS sessions are wrong")
            _assert_equal(len(client.get("/api/package-log/sessions").get_json()["sessions"]), 5, "no platform must list every session")
            _assert_equal(client.get("/api/package-log/sessions?platform=web").status_code, 400, "unknown platform must be refused")

            def adjust(session_id, qp):
                data = client.get(f"/api/package-log/logs?session_id={session_id}&qf=adjust&qp={qp}").get_json()
                _assert(data["ok"], f"quick filter failed: {data}")
                return [row["message"] for row in data["rows"]]

            # The session's own platform decides which quick filter list applies,
            # whatever platform the app is on (qp).
            _assert_equal(adjust(old_ios, "android"), ["[Adjust]: event tracked"], "iOS session must use the iOS Adjust filter")
            _assert_equal(adjust(old_android, "ios"), ["event tracked"], "Android session must use the Android Adjust filter (tag)")
        finally:
            lc._load_package_log_presets = original_presets
            lc.active_platform = original_platform
            if original_data_dir is None:
                os.environ.pop("EVENTINSPECTOR_DATA_DIR", None)
            else:
                os.environ["EVENTINSPECTOR_DATA_DIR"] = original_data_dir


def test_package_quick_filters_api() -> None:
    """Quick filters are user settings in the data dir, one file per platform."""
    original_data_dir = os.environ.get("EVENTINSPECTOR_DATA_DIR")
    with tempfile.TemporaryDirectory() as temp_dir:
        os.environ["EVENTINSPECTOR_DATA_DIR"] = temp_dir
        try:
            client = lc.app.test_client()
            for platform in ("android", "ios"):
                data = client.get(f"/api/package-quick-filters?platform={platform}").get_json()
                _assert(data["ok"] and data["is_default"], f"{platform} must start with the default quick filters")
                _assert_equal(data["filters"], data["defaults"], f"{platform} defaults are not served")
            good = {"id": "iap", "name": "IAP", "tag": " Unity ", "message1": " [iap] ", "message2": ""}
            bad_cases = [
                {"filters": [good]},
                {"platform": "web", "filters": [good]},
                {"platform": "android", "filters": "x"},
                {"platform": "android", "filters": [dict(good, name=" ")]},
                {"platform": "android", "filters": [dict(good, tag="", message1="", message2=" ")]},
                {"platform": "android", "filters": [dict(good, id="bad id")]},
                {"platform": "android", "filters": [good, dict(good)]},
                {"platform": "android", "filters": [dict(good, message1="x" * 201)]},
                {"platform": "ios", "filters": [good]},
                {"platform": "android", "filters": [dict(good, id=f"f{i}") for i in range(lc.PACKAGE_QUICK_FILTER_MAX + 1)]},
            ]
            for payload in bad_cases:
                _assert_equal(client.post("/api/package-quick-filters", json=payload).status_code, 400, f"invalid quick filters were accepted: {payload}")
            saved = client.post("/api/package-quick-filters", json={"platform": "android", "filters": [good]}).get_json()
            _assert_equal((saved["filters"][0]["tag"], saved["filters"][0]["message1"]), ("Unity", "[iap]"), "filter text must be trimmed")
            legacy = client.post("/api/package-quick-filters", json={"platform": "android", "filters": [dict(good, case_sensitive=True)]}).get_json()
            _assert(legacy["ok"] and "case_sensitive" not in legacy["filters"][0], "an old case_sensitive flag must be ignored, not stored")
            android_path = os.path.join(temp_dir, "package_quick_filters_android.json")
            ios_path = os.path.join(temp_dir, "package_quick_filters_ios.json")
            _assert(os.path.exists(android_path) and not os.path.exists(ios_path), "Android filters must be saved in their own file only")
            _assert(client.get("/api/package-quick-filters?platform=ios").get_json()["is_default"], "saving Android must not change iOS")
            ios_filter = dict(good, id="ios_iap", name="iOS IAP", tag="")
            client.post("/api/package-quick-filters", json={"platform": "ios", "filters": [ios_filter]})
            _assert(os.path.exists(ios_path), "iOS filters must be saved in their own file")
            _assert_equal(client.get("/api/package-quick-filters?platform=android").get_json()["filters"], saved["filters"], "saving iOS must not change Android")
            html = client.get("/").get_data(as_text=True)
            _assert('"name": "IAP"' in html and '"name": "iOS IAP"' in html, "both saved lists must be rendered into the page")
            with open(android_path, "w", encoding="utf-8") as handle:
                handle.write("{broken")
            _assert(client.get("/api/package-quick-filters?platform=android").get_json()["is_default"], "a broken file must fall back to defaults")
            client.post("/api/package-quick-filters", json={"platform": "android", "filters": [good]})
            reset = client.post("/api/package-quick-filters", json={"platform": "ios", "reset": True}).get_json()
            _assert(reset["is_default"] and not os.path.exists(ios_path), "reset must remove only that platform's file")
            _assert(os.path.exists(android_path), "resetting iOS must not touch the Android file")
            _assert(not any(name.startswith("package_quick_filters") for name in os.listdir(ROOT)), "quick filters must not be written into the app folder")
        finally:
            if original_data_dir is None:
                os.environ.pop("EVENTINSPECTOR_DATA_DIR", None)
            else:
                os.environ["EVENTINSPECTOR_DATA_DIR"] = original_data_dir


def test_macos_restart_relaunches_through_launchservices() -> None:
    """After an update, the Mac app restarts through `open` once the old process is gone."""
    _assert_equal(lc._macos_app_bundle("/Applications/EventInspector.app/Contents/MacOS/EventInspector"),
                  "/Applications/EventInspector.app" if sys.platform == "darwin" else "", "the .app bundle must be found from the executable")
    _assert_equal(lc._macos_app_bundle("/usr/bin/python3"), "", "a non-bundle executable must keep the old restart")
    calls = []

    class _Exit(Exception):
        pass

    def fake_popen(argv, **kwargs):
        calls.append((list(argv), kwargs))

    def fake_exit(code):
        raise _Exit(code)

    original = (lc.subprocess.Popen, lc.os._exit, lc.sys.platform, os.environ.get("EVENTINSPECTOR_RESTART_CMD"), os.environ.get("EVENTINSPECTOR_RESTART_ARGS"))
    try:
        lc.subprocess.Popen, lc.os._exit = fake_popen, fake_exit
        lc.sys.platform = "darwin"
        os.environ["EVENTINSPECTOR_RESTART_CMD"] = "/Applications/EventInspector.app/Contents/MacOS/EventInspector"
        os.environ["EVENTINSPECTOR_RESTART_ARGS"] = ""
        try:
            lc.app.test_client().post("/restart_app")
        except _Exit:
            pass
        _assert_equal(len(calls), 1, "restart must start exactly one relauncher")
        argv, kwargs = calls[0]
        _assert_equal(argv[:3], ["/bin/sh", "-c", lc.MACOS_RELAUNCH_SCRIPT], "Mac restart must go through the relaunch script")
        _assert_equal(argv[4:], [str(os.getpid()), "/Applications/EventInspector.app"], "relauncher must wait for this process and open the bundle")
        _assert(kwargs.get("start_new_session") is True, "relauncher must outlive the app process")
        _assert('kill -0 "$1"' in lc.MACOS_RELAUNCH_SCRIPT and '/usr/bin/open -a "$2"' in lc.MACOS_RELAUNCH_SCRIPT,
                "relauncher must wait for the old process, then open the bundle")
        if os.name != "nt":
            # `open` fails once (-600), then claims success without an app, then works.
            with tempfile.TemporaryDirectory() as tmp:
                count, bundle = os.path.join(tmp, "count"), os.path.join(tmp, "My App.app")
                stubs = {"open": f'echo "$2" >> "{count}"; [ "$(wc -l < "{count}")" -gt 1 ]',
                         "ps": f'[ "$(wc -l < "{count}")" -gt 2 ] && echo "{bundle}/Contents/MacOS/My App"; true'}
                script = lc.MACOS_RELAUNCH_SCRIPT.replace("sleep 0.5", "sleep 0").replace("sleep 1;", "sleep 0;")
                for name, body in stubs.items():
                    path = os.path.join(tmp, name)
                    with open(path, "w", encoding="utf-8") as handle:
                        handle.write("#!/bin/sh\n" + body + "\n")
                    os.chmod(path, 0o755)
                    script = script.replace({"open": "/usr/bin/open", "ps": "/bin/ps"}[name], f'"{path}"')
                lc.subprocess.Popen = original[0]
                done = subprocess.run(["/bin/sh", "-c", script, "relaunch", "99999999", bundle], capture_output=True, timeout=30)
                with open(count, encoding="utf-8") as handle:
                    opened = handle.read().splitlines()
                _assert_equal((done.returncode, opened), (0, [bundle] * 3), "relauncher must open again until the app runs, then stop")
                lc.subprocess.Popen = fake_popen

        calls.clear()
        os.environ["EVENTINSPECTOR_RESTART_CMD"] = "/usr/bin/python3"
        os.environ["EVENTINSPECTOR_RESTART_ARGS"] = "/tmp/desktop_app.py"
        try:
            lc.app.test_client().post("/restart_app")
        except _Exit:
            pass
        _assert_equal(calls[0][0], ["/usr/bin/python3", "/tmp/desktop_app.py"], "source runs keep the direct restart")
    finally:
        lc.subprocess.Popen, lc.os._exit, lc.sys.platform = original[0], original[1], original[2]
        for key, value in (("EVENTINSPECTOR_RESTART_CMD", original[3]), ("EVENTINSPECTOR_RESTART_ARGS", original[4])):
            if value is None:
                os.environ.pop(key, None)
            else:
                os.environ[key] = value


def test_package_quick_filter_upgrade_backup_export_import() -> None:
    """User filters survive updates, new defaults are appended once, broken files are kept, export/import round-trips."""
    original_data_dir = os.environ.get("EVENTINSPECTOR_DATA_DIR")
    original_home = {key: os.environ.get(key) for key in ("HOME", "USERPROFILE")}
    original_defaults = lc.DEFAULT_PACKAGE_QUICK_FILTERS
    with tempfile.TemporaryDirectory() as temp_dir:
        os.environ["EVENTINSPECTOR_DATA_DIR"] = temp_dir
        # A home without Downloads first, so exports never touch the real Downloads folder.
        fake_home = os.path.join(temp_dir, "home")
        os.makedirs(fake_home)
        os.environ["HOME"] = os.environ["USERPROFILE"] = fake_home
        try:
            client = lc.app.test_client()
            path = os.path.join(temp_dir, "package_quick_filters_android.json")
            mine = {"id": "fmine", "name": "Mine", "tag": "", "message1": "my text", "message2": "", "message3": ""}
            kept = [dict(f) for f in original_defaults["android"] if f["id"] != "ads_event"] + [mine]
            # A file saved before seen_defaults existed: nothing is added back.
            with open(path, "w", encoding="utf-8") as handle:
                json.dump({"version": 2, "platform": "android", "filters": kept}, handle)
            filters, is_default = lc._load_package_quick_filters("android")
            _assert(not is_default and [f["id"] for f in filters] == [f["id"] for f in kept], "a legacy file must load unchanged (deleted defaults stay deleted)")
            with open(path, encoding="utf-8") as handle:
                _assert_equal(sorted(json.load(handle)["seen_defaults"]), sorted(f["id"] for f in original_defaults["android"]), "a legacy file must record the defaults it has seen")

            # A newer release ships a new default: it is appended once, nothing else changes.
            new_default = {"id": "iap", "name": "IAP", "tag": "", "message1": "[iap]", "message2": "", "message3": ""}
            lc.DEFAULT_PACKAGE_QUICK_FILTERS = {"android": tuple(original_defaults["android"]) + (new_default,), "ios": original_defaults["ios"]}
            filters, _ = lc._load_package_quick_filters("android")
            _assert_equal([f["id"] for f in filters], [f["id"] for f in kept] + ["iap"], "a new default must be appended after the user's filters")
            _assert_equal(filters[len(kept) - 1], mine, "the user's own filter must not change")
            with open(path, encoding="utf-8") as handle:
                _assert("iap" in json.load(handle)["seen_defaults"], "the added default must be remembered as seen")
            # The user deletes it: it must not come back.
            client.post("/api/package-quick-filters", json={"platform": "android", "filters": kept})
            filters, _ = lc._load_package_quick_filters("android")
            _assert("iap" not in [f["id"] for f in filters], "a default the user deleted must not come back")
            lc.DEFAULT_PACKAGE_QUICK_FILTERS = original_defaults

            # Broken files are kept as a backup, never silently overwritten.
            for broken in ("{broken", json.dumps({"filters": [{"id": "x"}]})):
                for name in os.listdir(temp_dir):
                    if ".broken-" in name:
                        os.remove(os.path.join(temp_dir, name))
                with open(path, "w", encoding="utf-8") as handle:
                    handle.write(broken)
                filters, is_default = lc._load_package_quick_filters("android")
                backups = [name for name in os.listdir(temp_dir) if name.startswith("package_quick_filters_android.json.broken-")]
                _assert(is_default and not os.path.exists(path), "a broken file must fall back to defaults and move aside")
                _assert_equal(len(backups), 1, "a broken file must be kept as one backup")
                with open(os.path.join(temp_dir, backups[0]), encoding="utf-8") as handle:
                    _assert_equal(handle.read(), broken, "the backup must hold the original bytes")

            # Export writes a file (no app window, no Downloads folder: into <data dir>/exports).
            _assert_equal(client.post("/api/package-quick-filters/export", json={"platform": "android", "filters": [dict(mine, name="")]}).status_code, 400, "invalid filters must not be exported")
            exported = client.post("/api/package-quick-filters/export", json={"platform": "android", "filters": kept}).get_json()
            _assert(exported["ok"] and exported["path"].startswith(os.path.join(temp_dir, "exports")), f"export failed: {exported}")
            with open(exported["path"], encoding="utf-8") as handle:
                data = json.load(handle)
            _assert_equal((data["kind"], data["platform"], data["filters"]), (lc.PACKAGE_QUICK_FILTER_EXPORT_KIND, "android", kept), "exported file content is wrong")

            # In a browser the page saves the file itself: the API only returns the content.
            exports_before = sorted(os.listdir(os.path.join(temp_dir, "exports")))
            download = client.post("/api/package-quick-filters/export", json={"platform": "android", "filters": kept, "download": True}).get_json()
            _assert(download["ok"] and download["filename"].startswith("quick_filters_android_") and download["filename"].endswith(".json"), f"download export failed: {download}")
            _assert_equal(json.loads(download["content"]), data, "download content must equal the exported file")
            _assert_equal(sorted(os.listdir(os.path.join(temp_dir, "exports"))), exports_before, "download mode must not write a file on the server")
            # With a Downloads folder, exports go there by default.
            os.makedirs(os.path.join(fake_home, "Downloads"))
            to_downloads = client.post("/api/package-quick-filters/export", json={"platform": "android", "filters": kept}).get_json()
            _assert(to_downloads["ok"] and os.path.dirname(to_downloads["path"]) == os.path.join(fake_home, "Downloads"),
                    f"export must default to the Downloads folder: {to_downloads}")
            _assert_equal(lc._default_export_dir(os.path.join(temp_dir, "unused")), os.path.join(fake_home, "Downloads"),
                          "Package Log export must default to Downloads too")
            html = client.get("/").get_data(as_text=True)
            _assert("var packageNativeFileDialog = false;" in html, "without an app window the page must use the browser save path")
            _assert("window.showSaveFilePicker" in html and "download: true" in html, "browser export must let the user choose where to save")

            # Import validates and returns the list; it does not save by itself.
            _assert(not os.path.exists(path), "precondition: nothing saved")
            imported = client.post("/api/package-quick-filters/import", json={"platform": "android", "data": data}).get_json()
            _assert(imported["ok"] and imported["filters"] == kept, "import must return the exported filters")
            _assert(not os.path.exists(path), "import must not save until the user presses Save")
            wrong = client.post("/api/package-quick-filters/import", json={"platform": "ios", "data": data})
            _assert_equal((wrong.status_code, wrong.get_json()["error"]), (400, "wrong_platform"), "an Android file must not import into iOS")
            _assert_equal(client.post("/api/package-quick-filters/import", json={"platform": "android", "data": {"x": 1}}).status_code, 400, "a non-filter file must be refused")
            ios_with_tag = {"platform": "ios", "filters": [dict(mine, tag="Unity")]}
            _assert_equal(client.post("/api/package-quick-filters/import", json={"platform": "ios", "data": ios_with_tag}).status_code, 400, "iOS import must refuse a tag")
        finally:
            for key, value in original_home.items():
                if value is None:
                    os.environ.pop(key, None)
                else:
                    os.environ[key] = value
            lc.DEFAULT_PACKAGE_QUICK_FILTERS = original_defaults
            if original_data_dir is None:
                os.environ.pop("EVENTINSPECTOR_DATA_DIR", None)
            else:
                os.environ["EVENTINSPECTOR_DATA_DIR"] = original_data_dir


def test_package_quick_filter_history_query() -> None:
    """Recorded logs, session search and export apply the same quick filter as the live view."""
    original_data_dir = os.environ.get("EVENTINSPECTOR_DATA_DIR")
    with tempfile.TemporaryDirectory() as temp_dir, _TempPackageDb() as db:
        os.environ["EVENTINSPECTOR_DATA_DIR"] = temp_dir
        try:
            lc._init_package_log_db()
            conn = db.connect()
            session_id = conn.execute(
                "INSERT INTO package_log_sessions (package_id, started_at, ended_at, status) VALUES ('qf', ?, ?, 'stopped')",
                (time.time(), time.time()),
            ).lastrowid
            rows = [
                ("Unity", "[Ad,RewardedBidding, MAX] Raise"),
                ("Unity", "[Ad,InterstitialBidding] Raise"),
                ("AppLovinSdk", "[TaskCollectSignals] bidding token"),
                ("Adjust", "event tracked"),
                ("Unity", "100%_off [IAP] Entitlement adjust"),
                ("", "[Adjust]: Event tracked"),
            ]
            for tag, message in rows:
                conn.execute(
                    "INSERT INTO package_log_entries (session_id, created_at, time_display, device_id, device_name, level, tag, message, raw_log) VALUES (?, ?, '10:00:00.000', 'd', 'Dev', 'I', ?, ?, ?)",
                    (session_id, time.time(), tag, message, f"10:00:00.000 I {tag}: {message}"),
                )
            conn.commit()
            conn.close()
            client = lc.app.test_client()

            def messages(qf, qp="android"):
                # The session's own platform picks the quick filter list.
                db_conn = db.connect()
                db_conn.execute("UPDATE package_log_sessions SET platform = ? WHERE id = ?", (qp, session_id))
                db_conn.commit()
                db_conn.close()
                data = client.get(f"/api/package-log/logs?session_id={session_id}&qf={qf}&qp={qp}").get_json()
                _assert(data["ok"], f"history query failed for {qf}: {data}")
                return sorted(row["message"] for row in data["rows"])

            _assert_equal(messages("bidding"), ["[Ad,InterstitialBidding] Raise", "[Ad,RewardedBidding, MAX] Raise"], "Mediation must match every [ad, log")
            _assert_equal(messages("adjust"), ["event tracked"], "Android Adjust must match the tag only")
            _assert_equal(messages("adjust", "ios"), ["[Adjust]: Event tracked"], "iOS Adjust must search the whole log for adjust]")
            _assert_equal(messages("applovinsdk"), ["[TaskCollectSignals] bidding token"], "Applovinsdk must search the whole log")

            def typed(**query):
                params = "&".join(f"{key}={value}" for key, value in query.items())
                data = client.get(f"/api/package-log/logs?session_id={session_id}&{params}").get_json()
                return sorted(row["message"] for row in data["rows"])

            _assert_equal(typed(q1="raise"), ["[Ad,InterstitialBidding] Raise", "[Ad,RewardedBidding, MAX] Raise"], "Filter 1 search is wrong")
            _assert_equal(typed(q1="raise", q2="bidding", q4="max"), ["[Ad,RewardedBidding, MAX] Raise"], "Filter 3 (q4) must narrow Filter 1 + 2")
            _assert_equal(typed(q4="tracked"), ["[Adjust]: Event tracked", "event tracked"], "Filter 3 alone must search the whole log")
            two_boxes = [
                {"id": "two", "name": "Two", "tag": "", "message1": "raise", "message2": "rewarded"},
                {"id": "three", "name": "Three", "tag": "", "message1": "raise", "message2": "bidding", "message3": "interstitial"},
            ]
            client.post("/api/package-quick-filters", json={"platform": "android", "filters": two_boxes})
            _assert_equal(messages("two"), ["[Ad,RewardedBidding, MAX] Raise"], "Filter 2 must narrow the Filter 1 result")
            _assert_equal(messages("three"), ["[Ad,InterstitialBidding] Raise"], "quick filter Filter 3 must narrow Filter 1 + 2")
            _assert_equal(client.get(f"/api/package-log/logs?session_id={session_id}&qf=missing").status_code, 400, "unknown quick filter must be refused")
            custom = [
                {"id": "pct", "name": "Pct", "tag": "", "message1": "100%_off", "message2": ""},
                {"id": "iap", "name": "IAP", "tag": "UNITY", "message1": "[IAP]", "message2": ""},
                {"id": "iap_lower", "name": "iap", "tag": "", "message1": "[iap]", "message2": "ENTITLEMENT"},
            ]
            _assert(client.post("/api/package-quick-filters", json={"platform": "android", "filters": custom}).get_json()["ok"], "custom filters were refused")
            _assert_equal(messages("pct"), ["100%_off [IAP] Entitlement adjust"], "filter text must be literal, not LIKE wildcards")
            _assert_equal(messages("iap"), ["100%_off [IAP] Entitlement adjust"], "tag + filter must ignore case")
            _assert_equal(messages("iap_lower"), ["100%_off [IAP] Entitlement adjust"], "filters must never be case sensitive")
            db_conn = db.connect()
            db_conn.execute("UPDATE package_log_sessions SET platform = 'ios' WHERE id = ?", (session_id,))
            db_conn.commit()
            db_conn.close()
            _assert_equal(client.get(f"/api/package-log/logs?session_id={session_id}&qf=pct&qp=android").status_code, 400, "an Android filter must not exist in an iOS session's list")
            # Recorded Log opens at the first row: page 1 is the oldest rows and
            # each next page (scroll / Load More) continues with newer rows.
            pages = []
            for offset in (0, 2, 4):
                page = client.get(f"/api/package-log/logs?session_id={session_id}&offset={offset}&limit=2").get_json()
                pages.append([row["message"] for row in page["rows"]])
            _assert_equal(pages, [[message for _, message in rows[i:i + 2]] for i in (0, 2, 4)],
                          "Recorded Log pages must run oldest first, top to bottom")
            _assert(page["has_more"] is False, "the last page must say there is nothing more")
        finally:
            if original_data_dir is None:
                os.environ.pop("EVENTINSPECTOR_DATA_DIR", None)
            else:
                os.environ["EVENTINSPECTOR_DATA_DIR"] = original_data_dir


def test_package_log_row_copy_contract() -> None:
    """Package Log / Recorded Log: Ctrl/Cmd+click picks rows, Ctrl+C copies them, popup text copies natively."""
    source_text = (ROOT / "Log_checker.py").read_text(encoding="utf-8", errors="ignore")
    _assert_equal(source_text.count("if (isRowToggleClick(e)) {"), 2, "Ctrl/Cmd+click must toggle rows in both the live and Recorded Log tables")
    for needle in (
        "toggleSelectedLogRow(row, selectedPackageRowKeys);",
        "toggleSelectedLogRow(row, selectedPackageHistoryRowKeys);",
        "return (e.ctrlKey || e.metaKey) && !e.shiftKey && !e.altKey;",
        "if (logDetailModal && !logDetailModal.classList.contains('hidden')) return;",
        "if (textSelection && !textSelection.isCollapsed && String(textSelection).trim()) return;",
        "if (!(await copyTextToClipboard(lines.join('\\\\n')))) console.error('Copy failed');",
    ):
        _assert(needle in source_text, f"row copy contract missing: {needle}")
    _assert("await navigator.clipboard.writeText(textToCopy);" not in source_text, "Ctrl+C rows must use copyTextToClipboard (desktop fallbacks)")


def test_price_rotation_exact_parser() -> None:
    source_text = (ROOT / "Log_checker.py").read_text(encoding="utf-8", errors="ignore")
    _assert('onclick="switchTab(\'PriceRotation\')">Bidding</button>' in source_text, "Price Rotation tab label must be Bidding")
    _assert(source_text.count('id="priceRotationTypeMax"') == 1, "MAX filter must exist exactly once")
    _assert('value="max"' in source_text, "MAX filter value is missing")
    _assert('id="priceRotationTypeAscendx"' not in source_text, "Ascendx Bidding filter must be hidden")
    _assert('id="priceRotationTypeCloudx"' not in source_text, "Cloudx Bidding filter must be hidden")
    _assert("rotationType === 'ascendx' || rotationType === 'cloudx'" in source_text, "hidden Bidding types must stay filtered in the UI")
    _assert(source_text.count('id="priceRotationTypeWaterfall"') == 1, "Waterfall filter must exist exactly once")
    _assert(source_text.count('id="priceRotationTypeInterstitialCap"') == 1, "InterstitialCap filter must exist exactly once")
    _assert(source_text.count('id="priceRotationAdTypeAll"') == 1, "Ad type All filter must exist exactly once")
    _assert(source_text.count('id="priceRotationAdTypeRewarded"') == 1, "Rewarded ad type filter must exist exactly once")
    _assert(source_text.count('id="priceRotationAdTypeInterstitial"') == 1, "Interstitial ad type filter must exist exactly once")
    _assert('value="rewarded"' in source_text and 'value="interstitial"' in source_text, "Rewarded/Interstitial filters are missing")
    _assert('value="waterfall"' in source_text, "Waterfall filter value is missing")
    valid = 'Unity : [Ad,RewardedBidding, CloudX] Raise: {"act":"demandFailedObserved","error":"WinnerBid not found"}'
    parsed = lc._parse_price_rotation_log(valid, "device-price")
    _assert(parsed is not None, "Price Rotation parser must accept the exact marker")
    _assert_equal(parsed["type"], "CloudX", "Price Rotation type should come from the marker")
    _assert('"act": "demandFailedObserved"' in parsed["details"], "Price Rotation details should format JSON")
    waterfall = lc._parse_price_rotation_log('Unity : [Ad,RewardedBidding, Waterfall] Raise: {"act":"bid"}', "device-price")
    _assert(waterfall is not None, "Price Rotation parser must accept the Waterfall marker")
    _assert_equal(waterfall["type"], "Waterfall", "Waterfall type should come from the marker")
    cap = lc._parse_price_rotation_log('Unity : [Ad,RewardedBidding] RewardedCapService: {"act":"cap"}', "device-price")
    _assert(cap is not None, "Price Rotation parser must accept the RewardedCapService marker")
    _assert_equal(cap["type"], "RewardedCap", "RewardedCapService must use the RewardedCap type")
    plain = lc._parse_price_rotation_log('Unity : [Ad,RewardedBidding] Raise: {"act":"bid"}', "device-price")
    _assert(plain is not None, "Price Rotation parser must accept a plain RewardedBidding marker")
    _assert_equal(plain["type"], "RewardedBidding", "A plain marker must use the RewardedBidding type")
    interstitial_raw = 'Unity : [Ad,InterstitialBidding, LevelPlay] Raise: {"act":"bid"}'
    interstitial = lc._parse_price_rotation_log(interstitial_raw, "device-price")
    _assert(interstitial is not None, "Price Rotation parser must accept the InterstitialBidding marker")
    _assert_equal(interstitial["type"], "LevelPlay", "Interstitial type should come from the marker")
    interstitial_cap = lc._parse_price_rotation_log('Unity : [Ad,InterstitialBidding] InterstitialCapService: {"act":"cap"}', "device-price")
    _assert(interstitial_cap is not None, "Price Rotation parser must accept the InterstitialCapService marker")
    _assert_equal(interstitial_cap["type"], "InterstitialCap", "InterstitialCapService must use the InterstitialCap type")
    interstitial_plain = lc._parse_price_rotation_log('Unity : [Ad,InterstitialBidding] Raise: {"act":"bid"}', "device-price")
    _assert(interstitial_plain is not None, "Price Rotation parser must accept a plain InterstitialBidding marker")
    _assert_equal(interstitial_plain["type"], "InterstitialBidding", "A plain marker must use the InterstitialBidding type")
    _assert(lc._parse_price_rotation_log(valid.replace("[Ad,RewardedBidding,", "[Ad,RewardedBiddingX,"), "device-price") is None, "Price Rotation marker must be exact")
    _assert(lc._parse_price_rotation_log(interstitial_raw.replace("[Ad,InterstitialBidding,", "[Ad,InterstitialBiddingX,"), "device-price") is None, "Interstitial marker must be exact")
    # The same markers without "Bidding" ([Ad,Rewarded...] / [Ad,Interstitial...]) are read the same way.
    for name in ("Banner", "MREC"):
        _assert(source_text.count(f'id="priceRotationAdType{name}"') == 1, f"{name} ad type filter must exist exactly once")
        _assert(f'value="{name.lower()}"' in source_text, f"{name} ad type filter value is missing")
    _assert(lc._parse_price_rotation_log('Unity : [Ad,LevelPlay,Banner] LevelPlayBannerAdWrapper->_OnAdLoaded', "device-price") is None,
            "LevelPlay banner callbacks are not Bidding logs")
    # The same markers without "Bidding" ([Ad,Rewarded...] / [Ad,Interstitial...]) and Banner/MREC are read the same way.
    for marker, name in (("[Ad,Rewarded", "Rewarded"), ("[Ad,Interstitial", "Interstitial"), ("[Ad,Banner", "Banner"), ("[Ad,MREC", "MREC")):
        typed = lc._parse_price_rotation_log(f'Unity : {marker}, LevelPlay] Raise: {{"act":"bid"}}', "device-price")
        _assert(typed is not None, f"Price Rotation parser must accept the {name} marker")
        _assert_equal(typed["bidding_name"], name, f"{name} marker must keep its ad type")
        _assert_equal(typed["type"], "LevelPlay", f"{name} type should come from the marker")
        short_cap = lc._parse_price_rotation_log(f'Unity : {marker}] {name}CapService: {{"act":"cap"}}', "device-price")
        _assert(short_cap is not None and short_cap["type"] == f"{name}Cap", f"{name}CapService must use the {name}Cap type")
        short_plain = lc._parse_price_rotation_log(f'Unity : {marker}] Raise: {{"act":"bid"}}', "device-price")
        _assert(short_plain is not None and short_plain["type"] == name, f"A plain {name} marker must use the {name} type")
        _assert(lc._parse_price_rotation_log(f'Unity : {marker}X, LevelPlay] Raise: {{"act":"bid"}}', "device-price") is None,
                f"{name} marker must be exact")
    # Games write "[Ad,Mrec,MAX]"; the marker is matched case-insensitively.
    mrec_mixed = lc._parse_price_rotation_log('Unity : [Ad,Mrec,MAX] MaxMrecRoute->_LogCallback: {"act":"bid"}', "device-price")
    _assert(mrec_mixed is not None and mrec_mixed["bidding_name"] == "MREC" and mrec_mixed["type"] == "MAX",
            "[Ad,Mrec marker must be read as MREC")
    mrec_cap = lc._parse_price_rotation_log('Unity : [Ad,Mrec] MrecCapService: {"act":"cap"}', "device-price")
    _assert(mrec_cap is not None and mrec_cap["type"] == "MRECCap", "MrecCapService must use the MRECCap type")
    _assert(lc._parse_price_rotation_log('Unity : [Ad,MrecX, MAX] Raise: {"act":"bid"}', "device-price") is None,
            "mixed-case MREC marker must still be exact")
    # A Banner log whose payload lists "mrec" placement ids stays a Banner row.
    banner_with_mrec_ids = lc._parse_price_rotation_log(
        'Unity : [Ad,Banner,MAX] MaxBannerRoute->_LogCallback: {"placement_ids":{"banner":"1","mrec":"2","rewarded":"3"}}',
        "device-price",
    )
    _assert(banner_with_mrec_ids is not None and banner_with_mrec_ids["bidding_name"] == "Banner",
            "a Banner log must keep the Banner ad type even when its payload mentions mrec")
    _assert("selectedAdTypeFilters.includes(adType)" in source_text and "String(res.bidding_name || '').toLowerCase()" in source_text,
            "Bidding ad type filter must use the row's [Ad,<Type> marker")
    _assert("selectedAdTypeFilters.some(value => rawLog.includes(value))" not in source_text,
            "Bidding ad type filter must not search payload words in the raw log")

    original_paused = lc.is_paused
    original_emit = lc.socketio.emit
    original_rows = list(lc.price_rotation_logs)
    try:
        lc.is_paused = False
        lc.price_rotation_logs.clear()
        lc.socketio.emit = lambda *_args, **_kwargs: None
        max_rewarded = lc._parse_price_rotation_log(
            'Unity : [Ad,RewardedBidding, MAX] Raise: {"act":"bid"}',
            "device-price",
        )
        max_rewarded_applovin = lc._parse_price_rotation_log(
            'Unity : [Ad,RewardedBidding, applovin] Raise: {"act":"bid"}',
            "device-price",
        )
        max_interstitial = lc._parse_price_rotation_log(
            'Unity : [Ad,InterstitialBidding, MAX] Raise: {"act":"bid"}',
            "device-price",
        )
        max_interstitial_applovin = lc._parse_price_rotation_log(
            'Unity : [Ad,InterstitialBidding, applovin] Raise: {"act":"bid"}',
            "device-price",
        )
        _assert(
            all(parsed and parsed["type"] in {"MAX", "applovin"} for parsed in (
                max_rewarded,
                max_rewarded_applovin,
                max_interstitial,
                max_interstitial_applovin,
            )),
            "MAX markers must parse for Rewarded and Interstitial bidding",
        )
        for raw_log in (
            'Unity : [Ad,RewardedBidding, MAX] Raise: {"act":"bid"}',
            'Unity : [Ad,RewardedBidding, applovin] Raise: {"act":"bid"}',
            'Unity : [Ad,InterstitialBidding, MAX] Raise: {"act":"bid"}',
            'Unity : [Ad,InterstitialBidding, applovin] Raise: {"act":"bid"}',
        ):
            lc.process_price_rotation_log(raw_log, "device-price")
        _assert_equal(len(lc.price_rotation_logs), 4, "MAX Bidding variants must remain visible")

        lc.process_price_rotation_log(valid, "device-price")
        _assert_equal(len(lc.price_rotation_logs), 4, "hidden Cloudx Bidding logs must not be stored")
        lc.process_price_rotation_log(
            'Unity : [Ad,InterstitialBidding, Ascendx] Raise: {"act":"bid"}',
            "device-price",
        )
        _assert_equal(len(lc.price_rotation_logs), 4, "hidden Ascendx Bidding logs must not be stored")
    finally:
        lc.is_paused = original_paused
        lc.socketio.emit = original_emit
        lc.price_rotation_logs.clear()
        lc.price_rotation_logs.extend(original_rows)


def test_load_ads_provider_contract() -> None:
    original_platform = lc.active_platform
    original_recording_state = dict(lc.recording_states["LoadAdsExt"])
    original_emit = lc.socketio.emit
    try:
        lc.active_platform = "ios"
        lc.recording_states["LoadAdsExt"].update({"is_recording": True, "current_sheet": None})
        lc.load_ads_ext_events.clear()
        lc.unique_load_ads_ext.clear()
        emitted = []
        lc.socketio.emit = lambda event, payload: emitted.append((event, payload))

        ios_line = (
            'Appmetrica TrackAdRevenueEvent: '
            '{"AdRevenueValue":"0.01","Currency":"USD","AdNetwork":"unityads",'
            '"AdType":2,"Payload":{"ad_platform":"cloudx",'
            '"ad_network":"unityads","ad_format":"interstitial"},"Precision":null}'
        )
        lc.process_load_ads_ext_log(ios_line, "ios-load-ads")
        _assert_equal(len(lc.load_ads_ext_events), 1, "iOS AppMetrica Load Ads row was not recorded")
        _assert_equal(lc.load_ads_ext_events[0].get("provider"), "cloudx", "iOS provider was not extracted")

        # Provider is not unique: the same provider may appear for another network.
        second_ios_line = ios_line.replace('"AdNetwork":"unityads"', '"AdNetwork":"applovin"')
        second_ios_line = second_ios_line.replace('"ad_network":"unityads"', '"ad_network":"applovin"')
        lc.process_load_ads_ext_log(second_ios_line, "ios-load-ads")
        _assert_equal(len(lc.load_ads_ext_events), 2, "duplicate Provider must remain visible for another network")
        _assert(all(row.get("provider") == "cloudx" for row in lc.load_ads_ext_events), "provider values changed unexpectedly")

        # Same network/format from another provider is a distinct record.
        third_ios_line = ios_line.replace('"ad_platform":"cloudx"', '"ad_platform":"ascendx"')
        lc.process_load_ads_ext_log(third_ios_line, "ios-load-ads")
        _assert_equal(len(lc.load_ads_ext_events), 3, "different providers must not collide in dedup")
        _assert_equal(lc.load_ads_ext_events[-1].get("provider"), "ascendx", "second provider was not extracted")

        # Android's AdRevenue{...} parser must use the nested ad_platform too.
        lc.active_platform = "android"
        android_line = (
            'AdRevenue Received: AdRevenue{adType=rewarded,adNetwork=ironsource,'
            'payload={"ad_platform":"ironsource","ad_network":"ironsource",'
            '"ad_format":"rewarded"}}'
        )
        lc.process_load_ads_ext_log(android_line, "android-load-ads")
        android_rows = [row for row in lc.load_ads_ext_events if row.get("device_id") == "android-load-ads"]
        _assert_equal(len(android_rows), 1, "Android AppMetrica Load Ads row was not recorded")
        _assert_equal(android_rows[0].get("provider"), "ironsource", "Android provider was not extracted")

        rendered = lc.app.test_client().get("/").get_data(as_text=True)
        _assert('>Load Ads</button>' in rendered, "Load Ads tab label was not updated")
        _assert("Record Load Ads:" in rendered, "Load Ads recording label was not updated")
        _assert('>Provider</th>' in rendered, "Load Ads Provider column is missing")
        _assert('"provider": _normalize_load_ads_provider(provider)' in (ROOT / "Log_checker.py").read_text(encoding="utf-8"), "Sheet provider payload is missing")
    finally:
        lc.active_platform = original_platform
        lc.recording_states["LoadAdsExt"].clear()
        lc.recording_states["LoadAdsExt"].update(original_recording_state)
        lc.load_ads_ext_events.clear()
        lc.unique_load_ads_ext.clear()
        lc.socketio.emit = original_emit


def test_load_ads_levelplay_displayed() -> None:
    """LevelPlay onAdDisplayed()/onBannerAdDisplayed() lines add Ironsource Load Ads rows;
    the AppMetrica AdRevenue rows keep working beside them."""
    original_platform = lc.active_platform
    original_recording_state = dict(lc.recording_states["LoadAdsExt"])
    original_emit = lc.socketio.emit
    original_send_to_sheet = lc.send_to_sheet
    original_rows = list(lc.load_ads_ext_events)
    original_unique = set(lc.unique_load_ads_ext)
    sheet_rows = []
    try:
        lc.active_platform = "android"
        lc.recording_states["LoadAdsExt"].update({"is_recording": True, "current_sheet": "LP1"})
        lc.load_ads_ext_events.clear()
        lc.unique_load_ads_ext.clear()
        lc.socketio.emit = lambda *args, **kwargs: None
        lc._clear_live_table_pending()
        lc.send_to_sheet = lambda *args: sheet_rows.append(args)
        rewarded = ("12-16 17:23:53.976 4442 4442 I LevelPlaySDK: CALLBACK: Eb a.onAdDisplayed - "
                    "LevelPlayRewardedAdListener.onAdDisplayed() adInfo: adId: ad2b6e65, adUnitId: hjzj7241aqrew3q0, "
                    "adUnitName: Rewarded, adSize: null, adFormat: rewarded_video, placementName: , "
                    "auctionId: c9f60900_1931553527, country: VN, ab: N/A, segmentName: , adNetwork: bidmachine, "
                    "instanceName: Bidding, instanceId: default_16120961, revenue: 0.0168, precision: BID, "
                    "encryptedCPM: , creativeId: video_portrait")
        opened = ('12-16 17:23:53.985 4442 4442 I LevelPlaySDK: CALLBACK: ee l.run - onAdOpened() adInfo = '
                  '{"auctionId":"c9f60900_1931553527","adNetwork":"bidmachine","revenue":0.0168}')
        banner = ("17:29:21.089 LevelPlaySDK CALLBACK: Ta b - LevelPlayBannerAdViewListener.onBannerAdDisplayed() "
                  "adInfo: adId: 2eb43dca, adUnitId: 5g1pn3f2mj0ewchp, adUnitName: Banner, adSize: BANNER 320x50, "
                  "adFormat: banner, placementName: DefaultBanner, auctionId: 8ca200d0_886040183, country: VN, ab: N/A, "
                  "segmentName: , adNetwork: bigo, instanceName: Bidding, instanceId: 10184507-10859058, "
                  "revenue: 5.93E-7, precision: BID, encryptedCPM: , creativeId: 2222899")
        interstitial = ("17:30:52.905\tLevelPlaySDK\tCALLBACK: sb a.onAdDisplayed - "
                        "LevelPlayInterstitialAdListener.onAdDisplayed() adInfo: adId: 2a3846cc, adUnitId: 3i0z2zd6lxxllzd2, "
                        "adUnitName: Interstitial, adSize: null, adFormat: interstitial, placementName: , "
                        "auctionId: c2f2ba30_756492851, country: VN, ab: N/A, segmentName: , adNetwork: bigo, "
                        "instanceName: Bidding, instanceId: 10184507-10611140, revenue: 5.29493E-5, precision: BID, "
                        "encryptedCPM: , creativeId: 1816703")
        mrec = banner.replace("adUnitName: Banner, adSize: BANNER 320x50", "adUnitName: MREC, adSize: MEDIUM_RECTANGLE 300x250")
        for line in (rewarded, opened, banner, interstitial, rewarded, mrec):
            lc.process_load_ads_ext_log(line, "android-levelplay")
        rows = [(row["provider"], row["ad_network"], row["ad_format"]) for row in lc.load_ads_ext_events]
        _assert_equal(rows, [("ironsource", "bidmachine", "REWARDED"), ("ironsource", "bigo", "BANNER"),
                             ("ironsource", "bigo", "INTERSTITIAL"), ("ironsource", "bigo", "MREC")],
                      "LevelPlay displayed callbacks give one Ironsource row each; onAdOpened is not counted twice")
        _assert(lc.load_ads_ext_events[0]["raw_log"].startswith("12-16 17:23:53.976"), "the raw log is kept")
        _assert_equal([(r[1], r[2], r[4], r[5]) for r in sheet_rows][:1], [("bidmachine", "REWARDED", "LoadAdsExt", "ironsource")],
                      "LevelPlay rows go to the Load Ads sheet with provider Ironsource")

        # The old AppMetrica source is unchanged and still adds its own row.
        lc.process_load_ads_ext_log(
            "AdRevenue Received: AdRevenue{adType=REWARDED, adNetwork='bidmachine', "
            'payload={"ad_platform":"ironsource","ad_network":"bidmachine","ad_format":"rewarded"}}',
            "android-levelplay")
        _assert_equal(len(lc.load_ads_ext_events), 5, "the AppMetrica Ironsource row is still recorded")

        lc.recording_states["LoadAdsExt"]["is_recording"] = False
        lc.process_load_ads_ext_log(interstitial.replace("bigo", "unityads"), "android-levelplay")
        _assert_equal(len(lc.load_ads_ext_events), 5, "nothing is recorded while Load Ads is not recording")
    finally:
        lc.active_platform = original_platform
        lc.recording_states["LoadAdsExt"].clear()
        lc.recording_states["LoadAdsExt"].update(original_recording_state)
        lc.load_ads_ext_events.clear()
        lc.load_ads_ext_events.extend(original_rows)
        lc.unique_load_ads_ext.clear()
        lc.unique_load_ads_ext.update(original_unique)
        lc.socketio.emit = original_emit
        lc.send_to_sheet = original_send_to_sheet


def test_load_ads_open_sheet_button() -> None:
    """Load Ads has an Open Sheet button for the recording spreadsheet."""
    sheet = "https://docs.google.com/spreadsheets/d/1nwem26A0bG1YIK5RG-ywGDGwvk_1TpD79MrTm2G5sz0/edit"
    _assert_equal(lc.LOAD_ADS_SHEET_URL, sheet, "Load Ads spreadsheet link")
    client = lc.app.test_client()
    rendered = client.get("/").get_data(as_text=True)
    for tab in ("LoadAds", "LoadAdsExt"):
        _assert(f'<a id="btnOpenSheet_{tab}" href="{sheet}" target="_blank"' in rendered,
                f"Open Sheet button is missing on {tab}")
    _assert("function openLoadAdsSheet(event, " in rendered and "api = '/api/load-ads/open-sheet'" in rendered,
            "desktop Open Sheet goes through the server")
    original_windows = getattr(lc.webview, "windows", None) if lc.webview else None
    opened = []
    import webbrowser
    original_open = webbrowser.open
    try:
        webbrowser.open = lambda url, new=0: opened.append(url) or True
        if lc.webview:
            lc.webview.windows = []
        _assert_equal(client.post("/api/load-ads/open-sheet").get_json(), {"ok": False},
                      "without an app window the page opens the link itself")
        _assert_equal(opened, [], "nothing is opened on the server for a browser page")
        if lc.webview:
            lc.webview.windows = [object()]
            _assert_equal(client.post("/api/load-ads/open-sheet", data={"url": "https://evil.example"}).get_json(),
                          {"ok": True}, "the desktop app opens the sheet")
            _assert_equal(opened, [sheet], "only the fixed sheet link is opened")
            _assert_equal(client.post("/api/devices/open-sheet").get_json(), {"ok": True}, "the Devices sheet opens too")
            _assert_equal(opened[1:], [lc.SHARED_DEVICE_NAMES_SHEET_URL], "only the fixed Devices sheet link is opened")
    finally:
        webbrowser.open = original_open
        if lc.webview:
            lc.webview.windows = original_windows if original_windows is not None else []


def test_load_ads_max_contract() -> None:
    """MAX Load Ads rows must come from the exact MAX revenue callback fields."""
    original_platform = lc.active_platform
    original_recording_state = dict(lc.recording_states["LoadAdsExt"])
    original_emit = lc.socketio.emit
    original_send_to_sheet = lc.send_to_sheet
    original_rows = list(lc.load_ads_ext_events)
    original_unique = set(lc.unique_load_ads_ext)
    emitted = []
    sheet_rows = []
    try:
        lc.active_platform = "android"
        lc.recording_states["LoadAdsExt"].update({"is_recording": True, "current_sheet": "NG381"})
        lc.load_ads_ext_events.clear()
        lc.unique_load_ads_ext.clear()
        lc.socketio.emit = lambda event, payload: emitted.append((event, payload))
        lc._clear_live_table_pending()
        lc.send_to_sheet = lambda *args: sheet_rows.append(args)

        samples = [
            "09-03 11:39:34.462\tcom.indiez.nonogram\t13912\t-\tD\tAppLovinSdk\t [MaxInterstitialAd] MaxAdRevenueListener.onAdRevenuePaid(ad=MediatedAd{thirdPartyAdPlacementId=945322059, adUnitId=test_mode_interstitial, format=INTER, networkName='Pangle'}), listener=null",
            "09-03 11:40:05.062\tcom.indiez.nonogram\t13912\t-\tD\tAppLovinSdk\t [MaxRewardedAd] MaxAdRevenueListener.onAdRevenuePaid(ad=MediatedAd{thirdPartyAdPlacementId=945322060, adUnitId=test_mode_rewarded_TIKTOK_BIDDING, format=REWARDED, networkName='Pangle'}), listener=null",
            "09-03 11:41:13.494\tcom.indiez.nonogram\t13912\t-\tD\tAppLovinSdk\t [MaxAdView] MaxAdRevenueListener.onAdRevenuePaid(ad=MediatedAd{thirdPartyAdPlacementId=980040498, adUnitId=test_mode_banner, format=BANNER, networkName='Pangle'}), listener=null",
            "09-03 11:41:23.051\tcom.indiez.nonogram\t13912\t-\tD\tAppLovinSdk\t [MaxAdView] MaxAdRevenueListener.onAdRevenuePaid(ad=MediatedAd{thirdPartyAdPlacementId=980040498, adUnitId=test_mode_banner, format=BANNER, networkName='Pangle'}), listener=null",
            "09-03 11:41:35.454\tcom.indiez.nonogram\t13912\t-\tD\tAppLovinSdk\t [MaxAdView] MaxAdRevenueListener.onAdRevenuePaid(ad=MediatedAd{thirdPartyAdPlacementId=982160535, adUnitId=test_mode_mrec, format=MREC, networkName='Pangle'}), listener=null",
        ]
        for line in samples:
            lc.process_load_ads_max_log(line, "device-max")

        rows = list(lc.load_ads_ext_events)
        _assert_equal(len(rows), 4, "MAX Load Ads must keep one row per network/format")
        _assert_equal({row.get("ad_format") for row in rows}, {"INTER", "REWARDED", "BANNER", "MREC"}, "MAX formats were not parsed from MediatedAd")
        _assert(all(row.get("provider") == "MAX" for row in rows), "MAX Load Ads provider was not recorded")
        _assert(all(row.get("ad_network") == "Pangle" for row in rows), "MAX networkName was not parsed from the raw log")
        _assert(all(lc.MAX_LOAD_ADS_REVENUE_KEYWORD in row.get("raw_log", "") for row in rows), "MAX raw callback log was not preserved")
        _assert_equal(len(_live_rows_sent(emitted, "load_ads_ext")), 4, "MAX Load Ads rows were not emitted to the UI")
        _assert(not _live_rows_sent(emitted, "load_ads"), "MAX rows were emitted to the hidden Load Ads table")
        _assert_equal(len(sheet_rows), 4, "MAX Load Ads rows were not sent to the sheet")
        _assert(all(args[4:] == ("LoadAdsExt", "MAX") for args in sheet_rows), "MAX sheet payload used the wrong provider or tab")

        # Non-MAX diagnostics and disabled recording must never create rows.
        lc.process_load_ads_max_log("AppLovinSdk unrelated diagnostic format=BANNER networkName='Pangle'", "device-max")
        _assert_equal(len(lc.load_ads_ext_events), 4, "unrelated AppLovin diagnostics must be ignored")
        lc.recording_states["LoadAdsExt"]["is_recording"] = False
        lc.process_load_ads_max_log(samples[0], "device-max-2")
        _assert_equal(len(lc.load_ads_ext_events), 4, "MAX rows must respect Load Ads recording state")

        rendered = lc.app.test_client().get("/").get_data(as_text=True)
        _assert(rendered.count(">Provider</th>") >= 2, "Provider column must be present in both Load Ads tables")
    finally:
        lc.active_platform = original_platform
        lc.recording_states["LoadAdsExt"].clear()
        lc.recording_states["LoadAdsExt"].update(original_recording_state)
        lc.load_ads_ext_events.clear()
        lc.load_ads_ext_events.extend(original_rows)
        lc.unique_load_ads_ext.clear()
        lc.unique_load_ads_ext.update(original_unique)
        lc.socketio.emit = original_emit
        lc.send_to_sheet = original_send_to_sheet


def test_ios_load_ads_max_viewability_contract() -> None:
    """iOS MAX viewability dictionaries must become visible Load Ads rows."""
    original_platform = lc.active_platform
    original_recording_state = dict(lc.recording_states["LoadAdsExt"])
    original_emit = lc.socketio.emit
    original_send_to_sheet = lc.send_to_sheet
    original_rows = list(lc.load_ads_ext_events)
    original_unique = set(lc.unique_load_ads_ext)
    original_buffer = dict(lc.incomplete_ios_max_load_ads_logs)
    emitted = []
    sheet_rows = []
    try:
        lc.active_platform = "ios"
        lc.recording_states["LoadAdsExt"].update({"is_recording": True, "current_sheet": "NG381"})
        lc.load_ads_ext_events.clear()
        lc.unique_load_ads_ext.clear()
        lc.incomplete_ios_max_load_ads_logs.clear()
        lc.socketio.emit = lambda event, payload: emitted.append((event, payload))
        lc._clear_live_table_pending()
        lc.send_to_sheet = lambda *args: sheet_rows.append(args)

        lines = [
            "17:17:10 PixelArt [AppLovinSdk] DEBUG [ALHealthEventsReporter] Reporting mediated_ad_viewability_impression_called with extra parameters {",
            '    "ad_event_id" = "3a4fb284-4236-406f-a774-c763f28c3e5b";',
            '    "ad_format" = BANNER;',
            '    "ad_unit_id" = "test_mode_banner";',
            '    "adapter_class" = ALChartboostMediationAdapter;',
            '    "adapter_version" = "9.14.0.1";',
            '    "network_name" = "CHARTBOOST_NETWORK";',
            "}",
        ]
        for line in lines:
            lc.process_load_ads_max_log(line, "ios-max")

        rows = list(lc.load_ads_ext_events)
        _assert_equal(len(rows), 1, "iOS MAX viewability log did not create a Load Ads row")
        _assert_equal(rows[0].get("provider"), "MAX", "iOS MAX provider was not recorded")
        _assert_equal(rows[0].get("ad_network"), "CHARTBOOST_NETWORK", "iOS MAX network_name was not parsed")
        _assert_equal(rows[0].get("ad_format"), "BANNER", "iOS MAX ad_format was not parsed")
        _assert_equal(rows[0].get("adapter_class"), "ALChartboostMediationAdapter", "iOS MAX adapter class was not parsed")
        _assert_equal(rows[0].get("adapter_version"), "9.14.0.1", "iOS MAX adapter version was not parsed")
        _assert(lc.MAX_LOAD_ADS_VIEWABILITY_KEYWORD in rows[0].get("raw_log", ""), "iOS MAX raw multiline log was not preserved")
        _assert(_live_rows_sent(emitted, "load_ads_ext"), "iOS MAX row was not emitted to Load Ads")
        _assert_equal(sheet_rows[0][4:], ("LoadAdsExt", "MAX"), "iOS MAX sheet payload used the wrong tab or provider")
        _assert_equal(lc.incomplete_ios_max_load_ads_logs, {}, "completed iOS MAX log left a stale buffer")
    finally:
        lc.active_platform = original_platform
        lc.recording_states["LoadAdsExt"].clear()
        lc.recording_states["LoadAdsExt"].update(original_recording_state)
        lc.load_ads_ext_events.clear()
        lc.load_ads_ext_events.extend(original_rows)
        lc.unique_load_ads_ext.clear()
        lc.unique_load_ads_ext.update(original_unique)
        lc.incomplete_ios_max_load_ads_logs.clear()
        lc.incomplete_ios_max_load_ads_logs.update(original_buffer)
        lc.socketio.emit = original_emit
        lc.send_to_sheet = original_send_to_sheet


def test_ios_load_ads_max_viewability_record_boundary_contract() -> None:
    """A following iOS syslog record must not be appended to a MAX row."""
    original_platform = lc.active_platform
    original_recording_state = dict(lc.recording_states["LoadAdsExt"])
    original_emit = lc.socketio.emit
    original_send_to_sheet = lc.send_to_sheet
    original_rows = list(lc.load_ads_ext_events)
    original_unique = set(lc.unique_load_ads_ext)
    original_buffer = dict(lc.incomplete_ios_max_load_ads_logs)
    try:
        lc.active_platform = "ios"
        lc.recording_states["LoadAdsExt"].update({"is_recording": True, "current_sheet": "NG381"})
        lc.load_ads_ext_events.clear()
        lc.unique_load_ads_ext.clear()
        lc.incomplete_ios_max_load_ads_logs.clear()
        lc.socketio.emit = lambda *_args: None
        lc.send_to_sheet = lambda *_args: None

        combined = (
            "Sep 23 14:00:48 iPhone-11-pro PixelArt(AppLovinSDK)[2113] <Notice>: "
            "[AppLovinSdk] DEBUG [ALHealthEventsReporter] Reporting "
            "mediated_ad_viewability_impression_called with extra parameters {\n"
            '    "ad_format" = BANNER;\n'
            '    "adapter_class" = ALAppLovinMediationAdapter;\n'
            '    "adapter_version" = "13.6.4";\n'
            '    "network_name" = "APPLOVIN_EXCHANGE";\n'
            "}\n"
            "Sep 23 14:00:48 iPhone-11-pro PixelArt(AppLovinSDK)[2113] <Notice>: "
            "[ALPersistentPostbackManager] Enqueued postback: <ALPersistentPostback: "
            "uniqueIdentifier = D5D00408-C901-43E1-A632-D7B4B308E82E>\n"
            "Sep 23 14:00:48 iPhone-11-pro PixelArt(UIKitCore)[2113] <Notice>: "
            "Will add background task with taskName: <private>"
        )
        lc.process_load_ads_max_log(combined, "ios-max-boundary")

        rows = list(lc.load_ads_ext_events)
        _assert_equal(len(rows), 1, "combined iOS MAX chunk created the wrong row count")
        raw_log = rows[0].get("raw_log", "")
        _assert("ALPersistentPostbackManager" not in raw_log, "postback record leaked into MAX Load Ads")
        _assert("UIKitCore" not in raw_log, "UIKitCore record leaked into MAX Load Ads")
        _assert(raw_log.rstrip().endswith("}"), "MAX Load Ads row did not stop at its closing dictionary")
        _assert_equal(lc.incomplete_ios_max_load_ads_logs, {}, "record boundary test left a stale MAX buffer")
    finally:
        lc.active_platform = original_platform
        lc.recording_states["LoadAdsExt"].clear()
        lc.recording_states["LoadAdsExt"].update(original_recording_state)
        lc.load_ads_ext_events.clear()
        lc.load_ads_ext_events.extend(original_rows)
        lc.unique_load_ads_ext.clear()
        lc.unique_load_ads_ext.update(original_unique)
        lc.incomplete_ios_max_load_ads_logs.clear()
        lc.incomplete_ios_max_load_ads_logs.update(original_buffer)
        lc.socketio.emit = original_emit
        lc.send_to_sheet = original_send_to_sheet


def test_ios_load_ads_max_delegate_contract() -> None:
    """iOS MAX didDisplayAd/didPayRevenueForAd callbacks must become Load Ads rows."""
    original_platform = lc.active_platform
    original_recording_state = dict(lc.recording_states["LoadAdsExt"])
    original_emit = lc.socketio.emit
    original_send_to_sheet = lc.send_to_sheet
    original_rows = list(lc.load_ads_ext_events)
    original_unique = set(lc.unique_load_ads_ext)
    original_buffer = dict(lc.incomplete_ios_max_load_ads_logs)
    emitted = []
    sheet_rows = []
    try:
        lc.active_platform = "ios"
        lc.recording_states["LoadAdsExt"].update({"is_recording": True, "current_sheet": "NG381"})
        lc.load_ads_ext_events.clear()
        lc.unique_load_ads_ext.clear()
        lc.incomplete_ios_max_load_ads_logs.clear()
        lc.socketio.emit = lambda event, payload: emitted.append((event, payload))
        lc._clear_live_table_pending()
        lc.send_to_sheet = lambda *args: sheet_rows.append(args)

        samples = [
            "16 17:12 Galaxy-iphone PixelArt(AppLovinSDK)[42329] <Notice>: [AppLovinSdk] DEBUG [MAAdView] -[MAAdDelegate didDisplayAd: [ALMediatedAdViewAd thirdPartyAdPlacementIdentifier=mrec_regular, adUnitIdentifier=043278b2d7a2125b, format=MREC, networkName=APPLOVIN_EXCHANGE]], delegate: <SMLDelegate: 0x15f5b0190>",
            "16 19:22 Galaxy-iphone PixelArt(AppLovinSDK)[42329] <Notice>: [AppLovinSdk] DEBUG [MAInterstitialAd] -[MAAdDelegate didDisplayAd: [ALMediatedFullscreenAd thirdPartyAdPlacementIdentifier=inter_regular, adUnitIdentifier=5a0e30d201088d93, format=INTER, networkName=AppLovin]], delegate: <SMLDelegate: 0x166e5ec10",
            "16 21:39 Galaxy-iphone PixelArt(AppLovinSDK)[42329] <Notice>: [AppLovinSdk] DEBUG [MARewardedAd] -[MAAdDelegate didDisplayAd: [ALMediatedFullscreenAd thirdPartyAdPlacementIdentifier=inter_videoa, adUnitIdentifier=8738b82fc7f2f9b5, format=REWARDED, networkName=AppLovin]], delegate: <SMLDelegate: 0x166e5caf0>",
            "16 27:54 Galaxy-iphone PixelArt(AppLovinSDK)[42329] <Notice>: [AppLovinSdk] DEBUG [MAAdView] -[MAAdRevenueDelegate didPayRevenueForAd: [ALMediatedAdViewAd thirdPartyAdPlacementIdentifier=StR7aygvGBRCdKBc, adUnitIdentifier=4ffa27b3e6066b41, format=BANNER, networkName=Moloco]], delegate: <MAUnityAdManager: 0x14f40d180>",
        ]
        for line in samples:
            lc.process_load_ads_max_log(line, "ios-max-delegate")

        rows = list(lc.load_ads_ext_events)
        _assert_equal(len(rows), 4, "iOS MAX delegate callbacks did not create four Load Ads rows")
        _assert_equal(
            {(row.get("ad_network"), row.get("ad_format")) for row in rows},
            {
                ("APPLOVIN_EXCHANGE", "MREC"),
                ("AppLovin", "INTER"),
                ("AppLovin", "REWARDED"),
                ("Moloco", "BANNER"),
            },
            "iOS MAX delegate fields were not parsed",
        )
        _assert(all(row.get("provider") == "MAX" for row in rows), "iOS MAX delegate provider was not recorded")
        _assert(
            all(any(keyword in row.get("raw_log", "") for keyword in lc.MAX_LOAD_ADS_IOS_DELEGATE_KEYWORDS) for row in rows),
            "iOS MAX delegate raw logs were not preserved",
        )
        _assert_equal(len(_live_rows_sent(emitted, "load_ads_ext")), 4, "iOS MAX delegate rows were not emitted to the UI")
        _assert(not _live_rows_sent(emitted, "load_ads"), "iOS MAX delegate rows used the wrong UI event")
        _assert_equal(len(sheet_rows), 4, "iOS MAX delegate rows were not sent to the sheet")
        _assert(all(args[4:] == ("LoadAdsExt", "MAX") for args in sheet_rows), "iOS MAX delegate sheet target was wrong")

        duplicate = samples[0].replace("17:12", "17:13")
        lc.process_load_ads_max_log(duplicate, "ios-max-delegate")
        _assert_equal(len(lc.load_ads_ext_events), 4, "duplicate iOS MAX delegate callback was recorded twice")
    finally:
        lc.active_platform = original_platform
        lc.recording_states["LoadAdsExt"].clear()
        lc.recording_states["LoadAdsExt"].update(original_recording_state)
        lc.load_ads_ext_events.clear()
        lc.load_ads_ext_events.extend(original_rows)
        lc.unique_load_ads_ext.clear()
        lc.unique_load_ads_ext.update(original_unique)
        lc.incomplete_ios_max_load_ads_logs.clear()
        lc.incomplete_ios_max_load_ads_logs.update(original_buffer)
        lc.socketio.emit = original_emit
        lc.send_to_sheet = original_send_to_sheet


def test_levelplay_impression_data_callback_contract() -> None:
    source_text = (ROOT / "Log_checker.py").read_text(encoding="utf-8", errors="ignore")
    for marker in (
        "LevelPlayAdImpressionEventMapper->Map",
        "LevelPlayImpressionData - {ad_unit_name}",
        'return "Banner"',
        'return "Rewarded"',
        'return "Interstitial"',
    ):
        _assert(marker in source_text, f"LevelPlay callback contract is missing: {marker}")

    original_paused = lc.is_paused
    original_emit = lc.socketio.emit
    original_rows = list(lc.callback_ad_logs)
    emitted = []
    try:
        lc.is_paused = False
        lc.callback_ad_logs.clear()
        lc.socketio.emit = lambda event, payload: emitted.append((event, payload))
        lc._clear_live_table_pending()

        ad_units = {
            "Banner": {"mediationAdUnitName": "Banner", "adUnit": "banner", "adFormat": "banner"},
            "Rewarded": {"mediationAdUnitName": "Rewarded", "adUnit": "rewarded_video", "adFormat": "rewarded_video"},
            "Interstitial": {"mediationAdUnitName": "Interstitial", "adUnit": "interstitial", "adFormat": "interstitial"},
        }
        for expected_label, impression_data in ad_units.items():
            nested_json = json.dumps(impression_data, separators=(",", ":"))
            outer_json = json.dumps({"LevelPlayImpressionData": nested_json}, separators=(",", ":"))
            line = f"Unity LevelPlayAdImpressionEventMapper->Map: {outer_json}"
            lc.process_callback_and_ad_event_log(line, "device-levelplay")

        rows = list(lc.callback_ad_logs)
        _assert_equal(len(rows), 3, "LevelPlay impression mapper should add one callback row per ad unit")
        _assert_equal(
            [row["event_name"] for row in rows],
            ["LevelPlayImpressionData - Banner", "LevelPlayImpressionData - Rewarded", "LevelPlayImpressionData - Interstitial"],
            "LevelPlay impression callback names do not include the ad unit",
        )
        _assert(all(row["type"] == "Callback Levelplay" for row in rows), "LevelPlay impression mapper rows must use the LevelPlay callback filter")
        _assert(all("LevelPlayAdImpressionEventMapper->Map" in row["raw_log"] for row in rows), "LevelPlay impression raw logs were not preserved")
        _assert_equal(len(_live_rows_sent(emitted, "callback")), 3, "LevelPlay impression callbacks were not emitted to the Callback tab")

        # Existing LevelPlay listener callbacks must keep their old display name.
        lc.process_callback_and_ad_event_log("Unity LevelPlayInterstitialAdListener", "device-levelplay")
        _assert_equal(lc.callback_ad_logs[-1]["event_name"], "Interstitial", "existing LevelPlay listener name changed")
    finally:
        lc.is_paused = original_paused
        lc.callback_ad_logs.clear()
        lc.callback_ad_logs.extend(original_rows)
        lc.socketio.emit = original_emit


def test_max_callback_contract() -> None:
    """Callback tab: MAX route callbacks are "Callback Max"; Ascendx/Cloudx are gone."""
    source_text = (ROOT / "Log_checker.py").read_text(encoding="utf-8", errors="ignore")
    for marker in (
        'value="max_callback"',
        "max_callback: 'Callback Max',",
        "Callback Levelplay",
        'id="callbackTypeAll" name="callbackType" type="checkbox"',
        'id="callbackTypeCallback" name="callbackType" type="checkbox"',
        'id="callbackTypeMax" name="callbackType" type="checkbox"',
        'id="callbackTypeGadsme" name="callbackType" type="checkbox"',
        'id="callbackTypeAdverty5" name="callbackType" type="checkbox"',
        "selectedTypeFilters",
        "bindCallbackCheckboxGroup",
        'details-cell text-sm align-top"><div class="max-h-64 overflow-auto">${res.details}',
        'log-cell text-xs font-normal text-gray-600 align-top"><div class="max-h-64 overflow-auto whitespace-pre-wrap break-all">',
    ):
        _assert(marker in source_text, f"MAX callback contract is missing: {marker}")
    for gone in ("Callback Ascendx", "Callback Cloudx", "ascendx_callback", "cloudx_callback", "callbackTypeAscendx", "callbackTypeCloudx"):
        _assert(gone not in source_text, f"Callback tab must not keep {gone}")

    original_paused = lc.is_paused
    original_emit = lc.socketio.emit
    original_rows = list(lc.callback_ad_logs)
    emitted = []
    try:
        lc.is_paused = False
        lc.callback_ad_logs.clear()
        lc.socketio.emit = lambda event, payload: emitted.append((event, payload))
        lc._clear_live_table_pending()

        max_lines = (
            ('Nov 13 10:38:07 iPhone-12 PixelArt(UnityFramework)[690] <Notice>: [Ad,Interstitial, MAX] MaxInterstitialRoute->_OnAdRevenuePaid: {"AdLoadState":0,"Error":null}',
             "OnAdRevenuePaid - Interstitial"),
            ('11-11 09:21:11.729 13209 13307 I Unity   : [Ad,Rewarded, MAX] MaxRewardedRoute->_OnAdLoadFailed: {"code":204}',
             "OnAdLoadFailed - Reward"),
            ('11-11 09:21:11.729 13209 13307 I Unity   : [Ad,Banner,MAX] MaxBannerRoute->_OnAdClicked: {"placement":"bottom_banner"}',
             "OnAdClicked - Banner"),
            ('11-11 09:21:11.729 13209 13307 I Unity   : [Ad,Mrec,MAX] MaxMrecRoute->_OnAdHidden',
             "OnAdHidden - MREC"),
        )
        for line, _ in max_lines:
            lc.process_callback_and_ad_event_log(line, "device-callback")
        rows = list(lc.callback_ad_logs)
        _assert_equal([row["type"] for row in rows], ["Callback Max"] * len(max_lines), "MAX route callbacks must be Callback Max")
        _assert_equal([row["event_name"] for row in rows], [name for _, name in max_lines], "MAX callback name or ad type is wrong")
        _assert_equal(json.loads(rows[0]["json_data"]), {"AdLoadState": 0, "Error": None}, "MAX callback JSON details were not parsed")
        _assert_equal([row["raw_log"] for row in rows], [line for line, _ in max_lines], "MAX callback raw logs were not preserved")
        _assert_equal(len(_live_rows_sent(emitted, "callback")), len(rows), "MAX callbacks were not emitted to the Callback tab")

        # Route bookkeeping and the removed Ascendx/Cloudx providers add no row.
        for line in (
            '11-11 09:21:11.729 I Unity   : [Ad,Interstitial, MAX] MaxInterstitialRoute->TryLoad: {"act":"skipLoad"}',
            '11-11 09:21:11.729 I Unity   : [Ad,Rewarded, MAX] MaxRewardedRoute->_SetState: Loading',
            '11-11 09:21:11.729 I Unity   : [Ad,Banner,MAX] MaxBannerRoute->_LogCallback: {"banner":"1"}',
            "Unity [Ad,AscendX,Interstitial] _OnAdLoadedEvent",
            "Unity [Ad,AscendX,Reward] _OnAdReceivedRewardEvent",
            "Unity [Ad,CloudX,Interstitial] OnAdRevenuePaid",
            "Unity [Ad,CloudX,Reward] OnAdRewarded",
        ):
            lc.process_callback_and_ad_event_log(line, "device-callback")
        _assert_equal(len(lc.callback_ad_logs), len(max_lines), "non-callback MAX lines or Ascendx/Cloudx lines must add no Callback row")

        # LevelPlay listeners still land in Callback Levelplay.
        lc.process_callback_and_ad_event_log("Unity LevelPlayRewardedAdListener OnAdRewarded adInfo: adUnit:rewarded", "device-callback")
        _assert_equal(lc.callback_ad_logs[-1]["type"], "Callback Levelplay", "LevelPlay listener callbacks must stay Callback Levelplay")

        # iOS syslog writes \" as \134": Adverty5 and Gadsme payloads must still parse.
        for keyword, callback_type in (("[InPlayAds,Adverty] Adverty5InPlayAd", "Callback Adverty5"), ("[InPlayAds,Gadsme] GadsmeService", "Callback Gadsme")):
            line = ('Nov 13 16:15:27 iPhone-12 PixelArt(UnityFramework)[2235] <Notice>: ' + keyword +
                    r'->_OnAdPlacementRegisteredEvent: {"PlacementName":"game_play","class":"Adverty5InPlayAd",'
                    r'"placement":"{\134"name\134":\134"UIAdvertyFive320x50(Clone)\134",\134"Id\134":1,\134"IsActive\134":false}"}')
            lc.process_callback_and_ad_event_log(line, "device-callback")
            row = lc.callback_ad_logs[-1]
            _assert_equal(row["type"], callback_type, f"{callback_type} row type is wrong")
            _assert("JSON Parse Error" not in row["details"], f"{callback_type} iOS \\134 payload must parse")
            # "placement" holds JSON as a string: it is shown as an object.
            _assert_equal(json.loads(row["json_data"])["placement"], {"name": "UIAdvertyFive320x50(Clone)", "Id": 1, "IsActive": False},
                          f"{callback_type} placement must be expanded to JSON")
            _assert("UIAdvertyFive320x50(Clone)" in row["details"] and '\\&quot;' not in row["details"] and '\\"' not in row["details"],
                    f"{callback_type} details must show placement as a tree, not an escaped string")
            _assert_equal(row["raw_log"], line, f"{callback_type} raw log must keep the original text")

        # A payload cut over two lines (the continuation repeats the prefix) is one row.
        head = "Nov 16 10:42:56 iPhone-12 PixelArt(UnityFramework)[1468] <Notice>: [InPlayAds,Adverty] Adverty5Service->_GetUserData: "
        part1 = head + '{"userData":{"gender":0,"consentString":"CQtnz4AQ'
        part2 = head + 'kQkMwBIA2FQ","gppSid":{"value":0},"consented":true}}'
        before = len(lc.callback_ad_logs)
        lc.process_callback_and_ad_event_log(part1, "device-callback")
        _assert_equal(len(lc.callback_ad_logs), before, "a cut InPlayAds line must wait for its continuation")
        lc.process_callback_and_ad_event_log(part2, "device-callback")
        _assert_equal(len(lc.callback_ad_logs), before + 1, "a split InPlayAds record must become one row")
        joined = lc.callback_ad_logs[-1]
        _assert_equal(json.loads(joined["json_data"]),
                      {"userData": {"gender": 0, "consentString": "CQtnz4AQkQkMwBIA2FQ", "gppSid": {"value": 0}, "consented": True}},
                      "split InPlayAds JSON was joined wrongly")
        _assert_equal((joined["event_name"], joined["raw_log"]), ("_GetUserData", part1 + "\n" + part2),
                      "joined InPlayAds row must keep the method and both raw lines")
        # A cut line whose continuation never comes is still shown, after the wait.
        lc.process_callback_and_ad_event_log(part1, "device-other")
        lc.incomplete_inplayads_logs["device-other"]["started"] -= lc.INPLAYADS_JOIN_MAX_WAIT_SECONDS + 1
        lc.process_callback_and_ad_event_log("unrelated line", "device-other")
        _assert_equal((lc.callback_ad_logs[-1]["device_id"], lc.callback_ad_logs[-1]["raw_log"]), ("device-other", part1),
                      "a held InPlayAds line must be shown when its continuation never comes")
        _assert("device-other" not in lc.incomplete_inplayads_logs, "the stale InPlayAds buffer must be cleared")

        rendered = lc.app.test_client().get("/").get_data(as_text=True)
        _assert('id="callbackTypeMax"' in rendered and 'value="max_callback"' in rendered, "rendered Callback Max filter is missing")
        ordered_filters = [
            rendered.index('id="callbackTypeCallback"'),
            rendered.index('id="callbackTypeMax"'),
            rendered.index('id="callbackTypeGadsme"'),
            rendered.index('id="callbackTypeAdverty5"'),
        ]
        _assert_equal(ordered_filters, sorted(ordered_filters), "callback filters are not grouped in the requested order")
    finally:
        lc.is_paused = original_paused
        lc.callback_ad_logs.clear()
        lc.callback_ad_logs.extend(original_rows)
        lc.socketio.emit = original_emit


def test_bright_skad_ipa_inspection_contract() -> None:
    """Bright/SKAds reads SKAdNetworkItems only from the app Info.plist."""
    rendered = lc.app.test_client().get("/").get_data(as_text=True)
    _assert(">Bright/SKAds<" in rendered, "Bright tab label was not renamed")
    _assert('id="skAdNetworkList"' not in rendered, "standalone SKAdNetwork result list must be removed")
    _assert("renderSkAdNetworkIdentifiers" not in rendered, "standalone SKAdNetwork renderer must be removed")
    _assert('id="brightSkadPresetSelect"' in rendered, "Bright/SKAds preset selector is missing")
    _assert('id="brightSkadCompareBody"' in rendered, "Bright/SKAds comparison table is missing")
    _assert('id="brightSkadExtraWarning"' in rendered, "Bright/SKAds extra identifier warning is missing")
    _assert(
        rendered.index('id="brightSkadExtraWarning"') < rendered.index('id="brightSkadCompareBody"'),
        "Bright/SKAds extra identifier warning must appear before the comparison rows",
    )
    _assert("buildBrightSkadComparison" in rendered, "Bright/SKAds comparison renderer is missing")
    _assert("PASSED" in rendered, "Bright/SKAds comparison must use PASSED status")

    with tempfile.TemporaryDirectory(prefix="eventinspector_bright_skad_") as temp_dir:
        ipa_path = Path(temp_dir) / "Harness.ipa"
        app_plist = {
            "CFBundleDisplayName": "HarnessApp",
            "CFBundleName": "HarnessApp",
            "SKAdNetworkItems": [
                {"SKAdNetworkIdentifier": "app-one.skadnetwork"},
                {"SKAdNetworkIdentifier": "app-two.skadnetwork"},
            ],
        }
        bright_plist = {
            "CFBundleShortVersionString": "9.9.9",
            "SKAdNetworkItems": [
                {"SKAdNetworkIdentifier": "framework-only.skadnetwork"},
            ],
        }
        with zipfile.ZipFile(ipa_path, "w") as archive:
            archive.writestr("Payload/Harness.app/Info.plist", plistlib.dumps(app_plist))
            archive.writestr(
                "Payload/Harness.app/Frameworks/brdsdk.framework/Info.plist",
                plistlib.dumps(bright_plist),
            )

        result = lc._extract_brightsdk_version_from_ipa(str(ipa_path))
        _assert_equal(result.get("app_name"), "HarnessApp", "Bright/SKAds app name changed")
        _assert_equal(result.get("brightsdk_version"), "9.9.9", "BrightSDK version was not read")
        _assert_equal(
            result.get("skadnetwork_identifiers"),
            ["app-one.skadnetwork", "app-two.skadnetwork"],
            "SKAdNetwork list must come from the app Info.plist only",
        )
        _assert("framework-only.skadnetwork" not in result.get("skadnetwork_identifiers", []), "BrightSDK plist leaked into SKAdNetwork results")
        c192_ios = lc._load_sdk_check_presets()["C-192-iOS"]
        compare = lc._compare_bright_skad_preset(
            result.get("brightsdk_version"),
            result.get("skadnetwork_identifiers"),
            preset_name="C-192-iOS",
            preset=c192_ios,
        )
        version_row = next(row for row in compare["rows"] if row["kind"] == "BrightData")
        _assert_equal(version_row["status"], "FAILED", "BrightData mismatch must fail")
        for actual, expected, status in (("Not Found", "NOT FOUND", "PASSED"), ("", "NOT FOUND", "PASSED"), ("1.2", "NOT FOUND", "FAILED"),
                                         ("Not Found", "1.2", "MISSING"), ("1.2", "1.2", "PASSED")):
            row = lc._compare_bright_skad_preset(actual, [], preset={"bright": {"version": expected}})["rows"][0]
            _assert_equal(row["status"], status, f"BrightData {actual!r} against {expected!r}")
        _assert_equal(compare.get("extra_identifiers"), ["app-one.skadnetwork", "app-two.skadnetwork"], "IPA-only SKAdNetwork identifiers must be warned separately")
        with ipa_path.open("rb") as handle:
            response = lc.app.test_client().post(
                "/api/ipa/inspect",
                data={
                    "ipa_file": (handle, "Harness.ipa"),
                    "preset_name": "C-192-iOS",
                },
                content_type="multipart/form-data",
            )
        _assert_equal(response.status_code, 200, "Bright/SKAds IPA inspect endpoint failed")
        api_payload = response.get_json() or {}
        _assert_equal(api_payload.get("bright_compare", {}).get("preset_name"), "C-192-iOS", "IPA inspect did not apply the selected Bright/SKAds preset")
        _assert_equal(api_payload.get("bright_compare", {}).get("total_count"), 291, "IPA inspect Bright/SKAds compare row count changed")


def test_release_payload_sync() -> None:
    source_text = (ROOT / "Log_checker.py").read_text(encoding="utf-8", errors="ignore")
    manifest_path = ROOT / "Updates_2_5" / "remote_manifest.json"
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    log_item = next(item for item in manifest["files"] if item.get("path") == "Log_checker.py")
    _assert_equal(_sha256_file(ROOT / "Log_checker.py"), log_item["sha256"], "source/release Log_checker.py drift detected")
    _assert("compat_sha256" not in log_item, "canonical v2.5 payload must not select the stale compatibility source")
    remote_item = next(item for item in manifest["files"] if item.get("path") == "remote_update.py")
    _assert("compat_sha256" not in remote_item, "canonical updater payload must not select the stale compatibility source")
    _assert_equal(manifest["version"], CURRENT_RELEASE_VERSION, "v2.5 release manifest version changed")

    markers = {
        "release_badge": rf"v{re.escape(RELEASE_SOURCE_SERIES)} \({RELEASE_SOURCE_BUILD}\)</span>",
        "html_title": rf"<title>Event Inspector v{re.escape(RELEASE_SOURCE_SERIES)} \({RELEASE_SOURCE_BUILD}\)</title>",
        "socket_fallback": r"typeof window\.io === 'function'",
        "brightsdk_tab": r"switchTab\('BrightSDK'\)",
        "package_quick_select": r'id="packageQuickSelectList"',
        "check_update_call": r"result = remote_update\.check_for_updates\(\)",
    }

    for label, pattern in markers.items():
        source_match = re.search(pattern, source_text)
        _assert(source_match is not None, f"source missing {label}")

    for remote_contract in (
        "def _fetch_sdk_check_presets(force_remote=False):",
        "refresh_requested = request.args.get(\"refresh\"",
        "force_remote=refresh_requested",
        "const refreshQuery = force ? '&refresh=1'",
    ):
        _assert(remote_contract in source_text, f"canonical SDK preset refresh is missing: {remote_contract}")


def test_macos_architecture_contract() -> None:
    spec = (ROOT / "EventInspector.spec").read_text(encoding="utf-8", errors="ignore")
    workflow = (ROOT / ".github" / "workflows" / "macos-build.yml").read_text(encoding="utf-8", errors="ignore")
    build_script = (ROOT / "build" / "macos" / "build_macos.sh").read_text(encoding="utf-8", errors="ignore")
    _assert("target_arch='arm64'" not in spec, "macOS spec must not force Apple Silicon")
    _assert("MACOS_TARGET_ARCH" in spec, "macOS spec must accept an explicit target architecture")
    _assert("arch: arm64" in workflow and "arch: x86_64" in workflow, "macOS workflow must publish both architectures")
    _assert(
        "runner: macos-14" in workflow and "runner: macos-15-intel" in workflow,
        "macOS workflow must use native Apple Silicon and Intel runners",
    )
    _assert('x86_64) MACOS_TARGET_ARCH="x86_64"' in build_script, "macOS build script lost Intel host support")


def test_update_candidate_does_not_downgrade() -> None:
    candidates = [
        {"update_dir": "/tmp/build52", "build": 52, "source": "older"},
        {"update_dir": "/tmp/build53", "build": 53, "source": "current"},
        {"update_dir": "/tmp/build56", "build": 56, "source": "release"},
        {"update_dir": "/tmp/build54", "build": 54, "source": "older-release"},
    ]
    selected = desktop._select_prepared_update_candidate(candidates, bundled_build=53)
    _assert_equal(selected["build"], 56, "bundled build 53 must select the newest prepared update")
    _assert_equal(
        desktop._select_prepared_update_candidate(candidates[:2], bundled_build=53),
        None,
        "a prepared payload at or below the bundled build must be ignored",
    )
    _assert_equal(
        desktop._select_prepared_update_candidate(candidates[:1], bundled_build=None)["build"],
        52,
        "a client without a detected bundled build must keep update compatibility",
    )
    equal_build_candidate = [{"update_dir": "/tmp/build53-cache", "build": 53, "source": "same_build_cache"}]
    _assert_equal(
        desktop._select_prepared_update_candidate(equal_build_candidate, bundled_build=53),
        None,
        "a same-build prepared payload must not override the bundled source",
    )
    compatibility_candidate = [{"update_dir": "/tmp/build59", "build": CURRENT_RELEASE_BUILD, "source": "channel_state"}]
    _assert_equal(
        desktop._select_prepared_update_candidate(compatibility_candidate, bundled_build=53)["build"],
        CURRENT_RELEASE_BUILD,
        "a newer prepared payload must be accepted over the bundled build",
    )


def test_services_checker_google_billing_from_manifest() -> None:
    """Google Services & Meta-INF shows the Google Billing version from AndroidManifest meta-data."""
    service_path = ROOT / "services_checker" / "app.py"
    spec = importlib.util.spec_from_file_location("eventinspector_services_checker_billing", service_path)
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    try:
        spec.loader.exec_module(module)
        _assert_equal(module.TARGET_METADATA_KEYS_MAP.get("com.google.android.play.billingclient.version"), "Google Billing",
                      "the Play Billing meta-data key must map to Google Billing")
        found = {"metadata": {"Google Billing": "9.0.0", "Facebook ID": "123"}}
        module.extract_manifest_data = lambda apk_path: ([], dict(found["metadata"]), {}, None)
        _assert_equal(module.scan_manifest_for_google_services("x.apk"), {"Google Billing": "9.0.0"},
                      "only Google Services manifest values belong in the APK scan")
        found["metadata"] = {}
        _assert_equal(module.scan_manifest_for_google_services("x.apk"), {}, "an APK without Billing must not add a row")

        def broken(apk_path):
            raise RuntimeError("bad manifest")
        module.extract_manifest_data = broken
        _assert_equal(module.scan_manifest_for_google_services("x.apk"), {}, "a manifest error must not break the file scan")
        source = service_path.read_text(encoding="utf-8")
        _assert("found_file_versions.update(scan_manifest_for_google_services(apk_savelocation))" in source,
                "the APK scan must add the manifest Google Services versions")
    finally:
        sys.modules.pop(spec.name, None)


def test_services_checker_gradle_mapping_contract() -> None:
    service_source = (ROOT / "services_checker" / "app.py").read_text(encoding="utf-8")
    gradle_mapping = json.loads((ROOT / "services_checker" / "gradle_lib_mapping.json").read_text(encoding="utf-8"))
    gradle_presets = json.loads((ROOT / "services_checker" / "gradle_check_presets.json").read_text(encoding="utf-8"))
    podfile_presets = json.loads((ROOT / "services_checker" / "podfile_check_presets.json").read_text(encoding="utf-8"))
    podfile_mapping = json.loads((ROOT / "services_checker" / "podfile_lib_mapping.json").read_text(encoding="utf-8"))
    c192_gradle_lines = gradle_presets.get("C-192-Android", {}).get("lines") or []
    _assert(c192_gradle_lines, "C-192 Android Gradle preset is missing")
    expected_c191_max_lines = {
        "Mobilefuse - MAX\t1.12.0.0",
        "Ascendx - MAX\t1.12.0",
        "Yeahmobi/ Maticoo - MAX\t2.0.7.1",
        "TaurusX - MAX\t1.16.3.1",
    }
    _assert(
        expected_c191_max_lines.issubset(set(c192_gradle_lines)),
        "C-192 MAX Gradle preset entries are incomplete",
    )
    expected_c191_max_mapping = {
        "Mobilefuse - MAX": "com.applovin.mediation:mobilefuse-adapter",
        "Ascendx - MAX": "com.knorex:ascendx-mobile-sdk-max-custom-adapter",
        "Yeahmobi/ Maticoo - MAX": "io.github.maticooads:maticoo-adapter-max",
        "TaurusX - MAX": "com.applovin.mediation:taurusXAdapters",
    }
    for library_name, artifact_id in expected_c191_max_mapping.items():
        _assert_equal(
            gradle_mapping.get(library_name),
            artifact_id,
            f"C-192 MAX Gradle mapping changed for {library_name}",
        )
    _assert_equal(
        podfile_presets.get("C-180-iOS", {}).get("lines") or [],
        [
            "Kidoz Adapter\t2.2.0",
            "Kidoz SDK\t10.1.5",
            "Yeahmobi/ Maticoo Adapter\t2.2.0",
            "Yeahmobi/ Maticoo SDK\t2.2.0",
            "TaurusX SDK\t1.18.1",
            "TaurusX Adapter\t1.18.1",
            "Odeeo SDK\t3.10.0",
            "AppMetrica Analytics\t6.4.0",
            "Google UMP SDK\t3.1.0",
            "Ascendx adapter\t0.9.0",
            "Voodoo Adapter\t5.2.0.0",
            "Adjust/AdjustGoogleOd\t5.6.2",
        ],
        "C-180 iOS Podfile preset changed",
    )
    _assert_equal(
        podfile_mapping.get("TaurusX Adapter"),
        "TaurusxAdsSDK/IronSourceAdapter",
        "Podfile TaurusX mapping changed",
    )
    _assert_equal(
        podfile_mapping.get("Adjust/AdjustGoogleOd"),
        "Adjust/AdjustGoogleOdm",
        "Podfile Adjust mapping changed",
    )
    _assert("gradle_lib_mapping.json" in service_source, "Services Checker Gradle mapping file is missing")
    _assert("podfile_lib_mapping.json" in service_source, "Services Checker Podfile mapping file is missing")
    _assert("def _load_gradle_lib_mapping(" in service_source, "Services Checker Gradle mapping loader is missing")
    _assert("def _load_podfile_lib_mapping(" in service_source, "Services Checker Podfile mapping loader is missing")
    _assert("GRADLE_LIB_MAPPING =" not in service_source, "Gradle mapping must not remain hardcoded in app.py")
    _assert("PODFILE_LIB_MAPPING =" not in service_source, "Podfile mapping must not remain hardcoded in app.py")
    _assert_equal(
        service_source.count("def scan_gradle_for_versions("),
        1,
        "Services Checker must have one authoritative Gradle scanner",
    )
    _assert("import json" in service_source.split("# --- Flask Routes ---", 1)[0], "Services Checker preset JSON import is missing")
    _assert_equal(
        service_source.count("def _load_build_check_presets("),
        1,
        "Services Checker preset loader must be defined in the active source block",
    )
    for loader_name in ("_load_gradle_check_presets", "_load_podfile_check_presets"):
        _assert_equal(service_source.count(f"def {loader_name}("), 1, f"Services Checker loader missing: {loader_name}")
    for preset_file in (
        "apk_check_presets.json",
        "gradle_check_presets.json",
        "podfile_check_presets.json",
        "manifest_check_presets.json",
        "dependencies_check_presets.json",
    ):
        _assert(preset_file in service_source, f"Services Checker preset file is missing: {preset_file}")
    for remote_contract in (
        "import requests",
        "SERVICES_CHECKER_PRESET_BRANCHES",
        "SERVICES_CHECKER_GITHUB_API_URL",
        "def _fetch_services_checker_revision(",
        "SERVICES_CHECKER_COMMIT_SHA_PATTERN",
        "SERVICES_CHECKER_PRESET_FILENAMES",
        "SERVICES_CHECKER_REMOTE_DATA_FILENAMES",
        "def _remote_preset_urls(",
        "requests.get(",
        "response.raise_for_status()",
        "eventinspector_refresh={cache_bust}",
        '"Accept-Encoding": "identity"',
        "def _refresh_remote_preset_files(",
        "_remote_preset_refresh_lock = threading.Lock()",
        "with _remote_preset_refresh_lock:",
        "explicit_refresh = request.args.get(\"refresh\"",
        "refresh_requested = True",
        "forceRemote = false",
        "refreshQuery = forceRemote ? '&refresh=1'",
        "await loadBuildCheckPresets(true)",
        "function presetMatchesControl(control, preset)",
        "function syncBuildCheckPreset(control, select, clearManual = false)",
        "function restoreSelectedBuildCheckPreset(selectId)",
        "area.replaceChildren(messageDiv)",
        "let buildCheckPresetRequestSerial = 0;",
        "const requestSerial = ++buildCheckPresetRequestSerial;",
        "if (requestSerial !== buildCheckPresetRequestSerial) return;",
        "syncBuildCheckPreset(control, select)",
        "select.onchange = () => syncBuildCheckPreset(control, select, true)",
        "if (!response.ok) throw new Error('preset_request_failed:' + response.status)",
    ):
        _assert(remote_contract in service_source, f"Live Services Checker preset refresh is missing: {remote_contract}")
    _assert("'gradle_presets': gradle_presets" in service_source, "Gradle preset API group is missing")
    _assert("'podfile_presets': podfile_presets" in service_source, "Podfile preset API group is missing")
    required_mappings = {
        "Adjust Meta Referrer": "com.adjust.sdk:adjust-android-meta-referrer",
        "Adjust Samsung Referrer": "com.adjust.sdk:adjust-android-samsung-referrer",
        "Adjust Vivo Referrer": "com.adjust.sdk:adjust-android-vivo-referrer",
        "Adjust Xiaomi Referrer": "com.adjust.sdk:adjust-android-xiaomi-referrer",
        "Xiaomi Install Referrer": "com.miui.referrer:homereferrer",
        "Samsung Install Referrer": "store.galaxy.samsung.installreferrer:samsung_galaxystore_install_referrer",
    }
    for mapping_name, mapping_artifact in required_mappings.items():
        _assert_equal(
            gradle_mapping.get(mapping_name),
            mapping_artifact,
            f"Services Checker mapping changed or missing: {mapping_name}",
        )
    _assert("LINE Ads adapter" not in gradle_mapping, "LINE Ads mapping must remain removed")
    for control_id in (
        'id="apk-build-check-preset"',
        'id="gradle-build-check-preset"',
        'id="podfile-build-check-preset"',
        'id="manifest-check-preset"',
        'id="reload-apk-build-check-presets"',
        'id="reload-gradle-build-check-presets"',
        'id="reload-podfile-build-check-presets"',
        'id="reload-manifest-check-presets"',
    ):
        _assert(service_source.count(control_id) == 1, f"Services Checker preset control must exist once: {control_id}")
    _assert('platform: \'android\'' in service_source, "Android build preset filtering is missing")
    _assert('platform: \'ios\'' in service_source, "iOS build preset filtering is missing")
    _assert('presetMatchesControl(control, preset)' in service_source, "build preset platform filtering is missing")
    _assert('restoreSelectedBuildCheckPreset(\'apk-build-check-preset\')' in service_source, "APK preset must survive tab reset")
    _assert('restoreSelectedBuildCheckPreset(\'gradle-build-check-preset\')' in service_source, "Gradle preset must survive tab reset")
    _assert('restoreSelectedBuildCheckPreset(\'podfile-build-check-preset\')' in service_source, "Podfile preset must survive tab reset")
    _assert('SERVICES_CHECKER_PRESET_BRANCH = "main"' in service_source, "main must be the canonical preset branch")
    _assert(
        'SERVICES_CHECKER_PRESET_BRANCHES = (SERVICES_CHECKER_PRESET_BRANCH,)' in service_source,
        "preset refresh must not fall back to a stale release branch",
    )
    _assert("'refreshed_sources': refreshed_sources" in service_source, "preset reload must report the GitHub branch used")
    _assert('id="build-check-preset"' not in service_source, "obsolete global build preset selector must be removed")


def test_services_checker_live_preset_refresh_after_restart() -> None:
    """Catch the stale-cache regression with two fresh service imports."""
    import requests as service_requests

    service_path = ROOT / "services_checker" / "app.py"
    original_get = service_requests.get
    original_cache_dir = os.environ.get("EVENTINSPECTOR_PRESET_CACHE_DIR")
    revision = {"value": "old"}
    calls = []

    class FakeResponse:
        def __init__(self, payload):
            self.content = json.dumps(payload, separators=(",", ":")).encode("utf-8")

        def raise_for_status(self):
            return None

        def json(self):
            return json.loads(self.content.decode("utf-8"))

    def fake_get(url, **_kwargs):
        calls.append(url)
        if "api.github.com/repos/" in url:
            return FakeResponse({"sha": "a" * 40})
        _assert(
            "/services_checker/" in url
            and (
                "/main/services_checker/" in url
                or "/" + ("a" * 40) + "/services_checker/" in url
            ),
            f"preset refresh used a non-main source: {url}",
        )
        filename = url.split("/services_checker/", 1)[1].split("?", 1)[0]
        if filename == "gradle_lib_mapping.json":
            return FakeResponse({"Harness Library": f"com.example:harness-{revision['value']}"})
        if filename == "podfile_lib_mapping.json":
            return FakeResponse({"Harness Pod": f"PodHarness{revision['value']}"})
        if filename == "dependencies_lib_mapping.json":
            return FakeResponse({"Harness Dependency": {"native": f"com.example:dep-{revision['value']}"}})
        if filename == "dependencies_ios_report_mapping.json":
            return FakeResponse({"Harness Pod Dependency": {"native": f"pod:PodDep{revision['value']}"}})
        payload = {
            "C-191-Android": {
                "platform": "ios" if filename == "podfile_check_presets.json" else "android",
                "lines": [f"{filename}:{revision['value']}"],
            }
        }
        return FakeResponse(payload)

    module_names = []
    try:
        with tempfile.TemporaryDirectory(prefix="eventinspector_services_presets_") as cache_dir:
            os.environ["EVENTINSPECTOR_PRESET_CACHE_DIR"] = cache_dir
            service_requests.get = fake_get

            def load_service_module(name):
                spec = importlib.util.spec_from_file_location(name, service_path)
                _assert(spec is not None and spec.loader is not None, "Services Checker module could not be loaded")
                module = importlib.util.module_from_spec(spec)
                sys.modules[name] = module
                module_names.append(name)
                spec.loader.exec_module(module)
                return module

            first = load_service_module("eventinspector_services_checker_refresh_one")
            first_response = first.app.test_client().get("/api/build-check-presets?ts=1")
            _assert_equal(first_response.status_code, 200, "first Services Checker preset request failed")
            first_data = first_response.get_json()
            _assert_equal(
                first_data["manifest_presets"]["C-191-Android"]["lines"],
                ["manifest_check_presets.json:old"],
                "first Service Checker start did not load the remote preset",
            )
            _assert_equal(
                first._load_gradle_lib_mapping().get("Harness Library"),
                "com.example:harness-old",
                "first Services Checker start did not load the remote Gradle mapping",
            )
            _assert_equal(
                first._load_podfile_lib_mapping().get("Harness Pod"),
                "PodHarnessold",
                "first Services Checker start did not load the remote Podfile mapping",
            )

            revision["value"] = "new"
            second = load_service_module("eventinspector_services_checker_refresh_two")
            second_response = second.app.test_client().get("/api/build-check-presets?ts=2")
            _assert_equal(second_response.status_code, 200, "restart Services Checker preset request failed")
            second_data = second_response.get_json()
            _assert_equal(
                second_data["manifest_presets"]["C-191-Android"]["lines"],
                ["manifest_check_presets.json:new"],
                "Services Checker restart kept the stale per-user preset cache",
            )
            _assert_equal(
                second._load_gradle_lib_mapping().get("Harness Library"),
                "com.example:harness-new",
                "Services Checker restart kept the stale Gradle mapping cache",
            )
            _assert_equal(
                second._load_podfile_lib_mapping().get("Harness Pod"),
                "PodHarnessnew",
                "Services Checker restart kept the stale Podfile mapping cache",
            )
            _assert_equal(
                set(second_data["refreshed_files"]),
                {
                    "apk_check_presets.json",
                    "gradle_check_presets.json",
                    "gradle_lib_mapping.json",
                    "podfile_check_presets.json",
                    "podfile_lib_mapping.json",
                    "manifest_check_presets.json",
                    "dependencies_check_presets.json",
                    "dependencies_lib_mapping.json",
                    "dependencies_ios_check_presets.json",
                    "dependencies_ios_report_mapping.json",
                },
                "restart did not refresh all Services Checker preset files",
            )
            preset_calls = [url for url in calls if "/services_checker/" in url]
            _assert(
                preset_calls
                and all("/" + ("a" * 40) + "/services_checker/" in url for url in preset_calls),
                "preset source was not immutable main commit",
            )
    finally:
        service_requests.get = original_get
        for name in module_names:
            sys.modules.pop(name, None)
        if original_cache_dir is None:
            os.environ.pop("EVENTINSPECTOR_PRESET_CACHE_DIR", None)
        else:
            os.environ["EVENTINSPECTOR_PRESET_CACHE_DIR"] = original_cache_dir


def test_services_checker_git_value_reload_from_real_commit() -> None:
    """Require a real Git commit change to reach the same client process.

    A mocked requests.get can prove only that code paths exist. This test
    creates a temporary Git repository, serves its checked-in files over HTTP,
    changes a committed preset value, and verifies that the already imported
    Services Checker returns the new value after Reload.
    """
    service_path = ROOT / "services_checker" / "app.py"
    preset_filenames = (
        "apk_check_presets.json",
        "gradle_check_presets.json",
        "gradle_lib_mapping.json",
        "podfile_check_presets.json",
        "podfile_lib_mapping.json",
        "manifest_check_presets.json",
        "dependencies_check_presets.json",
        "dependencies_lib_mapping.json",
        "dependencies_ios_check_presets.json",
        "dependencies_ios_report_mapping.json",
    )
    original_cache_dir = os.environ.get("EVENTINSPECTOR_PRESET_CACHE_DIR")
    module_name = "eventinspector_services_checker_real_git_reload"

    def run_git(repo, *args):
        return subprocess.run(
            ["git", *args],
            cwd=repo,
            check=True,
            capture_output=True,
            text=True,
        ).stdout.strip()

    class QuietHandler(http.server.SimpleHTTPRequestHandler):
        def log_message(self, _format, *_args):
            return

    server = None
    try:
        with tempfile.TemporaryDirectory(prefix="eventinspector_git_presets_") as temp_dir:
            repo = Path(temp_dir) / "remote"
            cache_dir = Path(temp_dir) / "client-cache"
            (repo / "services_checker").mkdir(parents=True)
            run_git(repo, "init", "-q", "-b", "main")
            run_git(repo, "config", "user.email", "harness@example.invalid")
            run_git(repo, "config", "user.name", "EventInspector Harness")

            def write_presets(revision):
                for filename in preset_filenames:
                    if filename == "gradle_lib_mapping.json":
                        payload = {"Harness Library": f"com.example:harness-{revision}"}
                    elif filename == "podfile_lib_mapping.json":
                        payload = {"Harness Pod": f"PodHarness{revision}"}
                    elif filename == "dependencies_lib_mapping.json":
                        payload = {"Harness Dependency": {"native": f"com.example:dep-{revision}"}}
                    elif filename == "dependencies_ios_report_mapping.json":
                        payload = {"Harness Pod Dependency": {"native": f"pod:PodDep{revision}"}}
                    else:
                        payload = {
                            "C-191-Android": {
                                "platform": "ios" if filename == "podfile_check_presets.json" else "android",
                                "lines": [f"{filename}:{revision}"],
                                "harness_marker": revision,
                            }
                        }
                    (repo / "services_checker" / filename).write_text(
                        json.dumps(payload, sort_keys=True),
                        encoding="utf-8",
                    )

            write_presets("commit-one")
            run_git(repo, "add", "services_checker")
            run_git(repo, "commit", "-qm", "preset commit one")
            first_commit = run_git(repo, "rev-parse", "HEAD")

            server = http.server.ThreadingHTTPServer(
                ("127.0.0.1", 0),
                functools.partial(QuietHandler, directory=str(repo)),
            )
            threading.Thread(target=server.serve_forever, daemon=True).start()
            base_url = f"http://127.0.0.1:{server.server_port}/services_checker"

            os.environ["EVENTINSPECTOR_PRESET_CACHE_DIR"] = str(cache_dir)
            spec = importlib.util.spec_from_file_location(module_name, service_path)
            _assert(spec is not None and spec.loader is not None, "Services Checker module could not be loaded")
            module = importlib.util.module_from_spec(spec)
            sys.modules[module_name] = module
            spec.loader.exec_module(module)
            module._fetch_services_checker_revision = lambda: None
            module._remote_preset_urls = lambda filename, _revision=None: (
                ("git-fixture", f"{base_url}/{filename}")
                for _ in (0,)
            )

            client = module.app.test_client()
            first_response = client.get("/api/build-check-presets?refresh=1&ts=commit-one")
            _assert_equal(first_response.status_code, 200, "real Git preset request failed")
            first_data = first_response.get_json()
            _assert_equal(
                first_data["manifest_presets"]["C-191-Android"]["harness_marker"],
                "commit-one",
                "client did not receive the first committed Git value",
            )
            _assert_equal(
                module._load_gradle_lib_mapping().get("Harness Library"),
                "com.example:harness-commit-one",
                "client did not receive the first committed Gradle mapping",
            )
            _assert_equal(
                module._load_podfile_lib_mapping().get("Harness Pod"),
                "PodHarnesscommit-one",
                "client did not receive the first committed Podfile mapping",
            )
            first_digest = first_data["loaded_preset_files"]["manifest_check_presets.json"]["sha256"]
            _assert_equal(
                first_data["refreshed_sources"]["manifest_check_presets.json"],
                "git-fixture",
                "wrong Git source",
            )

            write_presets("commit-two")
            run_git(repo, "add", "services_checker")
            run_git(repo, "commit", "-qm", "preset commit two")
            second_commit = run_git(repo, "rev-parse", "HEAD")
            _assert(first_commit != second_commit, "harness Git fixture did not create a new commit")

            second_response = client.get("/api/build-check-presets?refresh=1&ts=commit-two")
            _assert_equal(second_response.status_code, 200, "real Git reload request failed")
            second_data = second_response.get_json()
            _assert_equal(
                second_data["manifest_presets"]["C-191-Android"]["harness_marker"],
                "commit-two",
                "client kept the old preset value after a real Git commit changed",
            )
            _assert_equal(
                module._load_gradle_lib_mapping().get("Harness Library"),
                "com.example:harness-commit-two",
                "client kept the old Gradle mapping after a real Git commit changed",
            )
            _assert_equal(
                module._load_podfile_lib_mapping().get("Harness Pod"),
                "PodHarnesscommit-two",
                "client kept the old Podfile mapping after a real Git commit changed",
            )
            second_digest = second_data["loaded_preset_files"]["manifest_check_presets.json"]["sha256"]
            _assert(first_digest != second_digest, "client preset hash did not change after Git commit")
            _assert_equal(
                set(second_data["refreshed_files"]),
                set(preset_filenames),
                "Reload did not download every Git-backed Service Checker preset",
            )
            _assert_equal(
                second_data["preset_revision"] != first_data["preset_revision"],
                True,
                "client revision marker did not change after Git commit",
            )
    finally:
        if server is not None:
            server.shutdown()
            server.server_close()
        sys.modules.pop(module_name, None)
        if original_cache_dir is None:
            os.environ.pop("EVENTINSPECTOR_PRESET_CACHE_DIR", None)
        else:
            os.environ["EVENTINSPECTOR_PRESET_CACHE_DIR"] = original_cache_dir


def test_sdk_preset_git_value_reload_from_real_commit() -> None:
    """Require a real Git commit change to reach the SDK preset client.

    This intentionally uses the real SDK endpoint and HTTP transport. The
    temporary repository gives the test two actual committed revisions without
    changing the production repository.
    """
    preset_filename = "sdk_check_presets.json"
    original_urls = list(lc.SDK_CHECK_PRESETS_REMOTE_URLS)

    def run_git(repo, *args):
        return subprocess.run(
            ["git", *args],
            cwd=repo,
            check=True,
            capture_output=True,
            text=True,
        ).stdout.strip()

    class QuietHandler(http.server.SimpleHTTPRequestHandler):
        def log_message(self, _format, *_args):
            return

    server = None
    try:
        with tempfile.TemporaryDirectory(prefix="eventinspector_sdk_git_presets_") as temp_dir:
            repo = Path(temp_dir) / "remote"
            repo.mkdir()
            run_git(repo, "init", "-q", "-b", "main")
            run_git(repo, "config", "user.email", "harness@example.invalid")
            run_git(repo, "config", "user.name", "EventInspector Harness")

            def write_preset(revision):
                payload = {
                    "C-191-Android": {
                        "platform": "android",
                        "lines": [f"Ads Network\tHarness-{revision}"],
                        "harness_marker": revision,
                    }
                }
                (repo / preset_filename).write_text(
                    json.dumps(payload, sort_keys=True),
                    encoding="utf-8",
                )

            write_preset("commit-one")
            run_git(repo, "add", preset_filename)
            run_git(repo, "commit", "-qm", "SDK preset commit one")
            first_commit = run_git(repo, "rev-parse", "HEAD")

            server = http.server.ThreadingHTTPServer(
                ("127.0.0.1", 0),
                functools.partial(QuietHandler, directory=str(repo)),
            )
            threading.Thread(target=server.serve_forever, daemon=True).start()
            lc.SDK_CHECK_PRESETS_REMOTE_URLS[:] = [
                f"http://127.0.0.1:{server.server_port}/{preset_filename}"
            ]

            client = lc.app.test_client()
            first_response = client.get("/api/sdk-check-presets?refresh=1&ts=commit-one")
            _assert_equal(first_response.status_code, 200, "real SDK Git preset request failed")
            first_data = first_response.get_json()
            _assert_equal(first_data.get("source"), "github", "SDK preset did not come from Git HTTP")
            _assert_equal(
                first_data["presets"]["C-191-Android"]["lines"],
                ["Ads Network\tHarness-commit-one"],
                "client did not receive the first committed SDK preset value",
            )

            write_preset("commit-two")
            run_git(repo, "add", preset_filename)
            run_git(repo, "commit", "-qm", "SDK preset commit two")
            second_commit = run_git(repo, "rev-parse", "HEAD")
            _assert(first_commit != second_commit, "harness SDK Git fixture did not create a new commit")

            second_response = client.get("/api/sdk-check-presets?refresh=1&ts=commit-two")
            _assert_equal(second_response.status_code, 200, "real SDK Git reload request failed")
            second_data = second_response.get_json()
            _assert_equal(
                second_data["presets"]["C-191-Android"]["lines"],
                ["Ads Network\tHarness-commit-two"],
                "client kept the old SDK preset value after a real Git commit changed",
            )
    finally:
        if server is not None:
            server.shutdown()
            server.server_close()
        lc.SDK_CHECK_PRESETS_REMOTE_URLS[:] = original_urls


def test_canonical_manifest_build_contract() -> None:
    manifest_path = ROOT / "Updates_2_5" / "remote_manifest.json"
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    _assert_equal(manifest.get("version"), CURRENT_RELEASE_VERSION, "canonical manifest must target the current build")
    payload_ref = str(manifest.get("payload_ref") or "").strip().lower()
    _assert(re.fullmatch(r"[0-9a-f]{40}", payload_ref) is not None, "canonical manifest payload_ref must be an immutable Git SHA")
    for item in manifest.get("files") or []:
        _assert("compat_sha256" not in item, "canonical manifest must not carry a compatibility payload hash")
        for url in [item.get("url"), *(item.get("urls") or [])]:
            _assert(
                payload_ref in str(url) and "/main/" not in str(url) and "@main/" not in str(url),
                f"canonical manifest URL must use immutable payload ref {payload_ref}: {url}",
            )
    protected_preset_paths = {
        "sdk_check_presets.json",
        "package_log_presets.json",
        "services_checker/apk_check_presets.json",
        "services_checker/gradle_check_presets.json",
        "services_checker/gradle_lib_mapping.json",
        "services_checker/podfile_check_presets.json",
        "services_checker/podfile_lib_mapping.json",
        "services_checker/manifest_check_presets.json",
        "services_checker/dependencies_check_presets.json",
        "services_checker/dependencies_lib_mapping.json",
        "services_checker/dependencies_ios_check_presets.json",
        "services_checker/dependencies_ios_lib_mapping.json",
        "services_checker/dependencies_ios_report_mapping.json",
        "shared_device_names.json",
    }
    manifest_paths = {str(item.get("path") or "").strip() for item in manifest.get("files") or []}
    _assert(not (manifest_paths & protected_preset_paths), "release manifest must not ship preset data")


def test_update_flow_canonical_v25() -> None:
    import remote_update as updater

    manifest_path = ROOT / "Updates_2_5" / "remote_manifest.json"
    manifest_bytes = manifest_path.read_bytes()
    manifest = json.loads(manifest_bytes)
    payloads = _immutable_manifest_payloads(manifest)
    original_home = os.environ.get("HOME")
    original_bundle_build = os.environ.get("EVENTINSPECTOR_BUNDLED_BUILD")
    original_bundle_source = os.environ.get("EVENTINSPECTOR_BUNDLED_BUILD_SOURCE")
    original_download_first = updater._download_first
    original_download_verified = updater._download_verified
    try:
        with tempfile.TemporaryDirectory(prefix="eventinspector_harness_") as temp_home:
            os.environ["HOME"] = temp_home
            os.environ["EVENTINSPECTOR_BUNDLED_BUILD"] = "1"
            os.environ["EVENTINSPECTOR_BUNDLED_BUILD_SOURCE"] = "detected"

            def fake_download_first(_urls, _timeout):
                return manifest_bytes, "harness://remote_manifest.json"

            def fake_download_verified(urls, _timeout, _expected_sha256=""):
                rel_path = next((path for path in payloads if any(url.endswith("/" + path) for url in urls)), None)
                _assert(rel_path is not None, f"unexpected update payload URL list: {urls}")
                return payloads[rel_path], f"harness://{rel_path}"

            updater._download_first = fake_download_first
            updater._download_verified = fake_download_verified

            first = updater.check_for_updates(force_refresh=True)
            _assert_equal(first.get("status"), "updated", "v2.5 client must prepare the release payload")
            _assert_equal(first.get("version"), CURRENT_RELEASE_VERSION, "prepared v2.5 payload version mismatch")
            prepared = updater.get_prepared_update_info()
            _assert_equal(prepared.get("build"), CURRENT_RELEASE_BUILD, "prepared v2.5 payload build mismatch")
            _assert(os.path.exists(os.path.join(prepared["update_dir"], "Log_checker.py")), "prepared Log_checker.py missing")
            _assert(
                os.path.exists(os.path.join(prepared["update_dir"], "services_checker", "bundletool-all-1.18.1.jar")),
                "prepared bundletool asset missing from the remote update payload",
            )
            _assert(
                os.path.exists(os.path.join(prepared["update_dir"], "services_checker", "axml_fallback.py")),
                "prepared dependency-free AXML fallback payload missing",
            )
            for preset_path in (
                "sdk_check_presets.json",
                "package_log_presets.json",
                "services_checker/apk_check_presets.json",
                "services_checker/gradle_check_presets.json",
                "services_checker/gradle_lib_mapping.json",
                "services_checker/podfile_check_presets.json",
                "services_checker/podfile_lib_mapping.json",
                "services_checker/manifest_check_presets.json",
                "services_checker/dependencies_check_presets.json",
                "services_checker/dependencies_lib_mapping.json",
                "services_checker/dependencies_ios_check_presets.json",
                "services_checker/dependencies_ios_lib_mapping.json",
                "services_checker/dependencies_ios_report_mapping.json",
                "shared_device_names.json",
            ):
                _assert(
                    not os.path.exists(os.path.join(prepared["update_dir"], *preset_path.split("/"))),
                    f"preset data must stay outside the prepared app update: {preset_path}",
                )

            selected = desktop._select_prepared_update_candidate(
                [{
                    "update_dir": prepared["update_dir"],
                    "build": prepared["build"],
                    "source": "harness-prepared-release",
                }],
                bundled_build=50,
            )
            _assert(selected is not None, f"bundle build 50 must accept the prepared build {CURRENT_RELEASE_BUILD} payload")
            _assert_equal(selected.get("build"), CURRENT_RELEASE_BUILD, f"prepared build {CURRENT_RELEASE_BUILD} was not selected")
            updated_source = Path(prepared["update_dir"], "Log_checker.py").read_text(
                encoding="utf-8", errors="ignore"
            )
            _assert("Default Ad Events" in updated_source, "prepared payload does not contain Default Ad Events")
            _assert(
                f"v{CURRENT_RELEASE_SERIES}({CURRENT_RELEASE_BUILD})" in updated_source,
                "prepared payload carries the wrong UI build marker",
            )

            second = updater.check_for_updates()
            _assert_equal(second.get("status"), "up_to_date", "same v2.5 payload must not download repeatedly")

    finally:
        updater._download_first = original_download_first
        updater._download_verified = original_download_verified
        if original_home is None:
            os.environ.pop("HOME", None)
        else:
            os.environ["HOME"] = original_home
        if original_bundle_build is None:
            os.environ.pop("EVENTINSPECTOR_BUNDLED_BUILD", None)
        else:
            os.environ["EVENTINSPECTOR_BUNDLED_BUILD"] = original_bundle_build
        if original_bundle_source is None:
            os.environ.pop("EVENTINSPECTOR_BUNDLED_BUILD_SOURCE", None)
        else:
            os.environ["EVENTINSPECTOR_BUNDLED_BUILD_SOURCE"] = original_bundle_source


def test_windows_portable_update_staging() -> None:
    """Windows must stage a new payload beside, not over, the active payload."""
    import remote_update as updater

    manifest_path = ROOT / "Updates_2_5" / "remote_manifest.json"
    manifest_bytes = manifest_path.read_bytes()
    manifest = json.loads(manifest_bytes)
    payloads = _immutable_manifest_payloads(manifest)
    original_os_name = updater.os.name
    original_user_data_dir = updater._user_data_dir
    original_download_first = updater._download_first
    original_download_verified = updater._download_verified
    try:
        with tempfile.TemporaryDirectory(prefix="eventinspector_windows_harness_") as temp_support:
            updater.os.name = "nt"
            updater._user_data_dir = lambda: temp_support

            active_dir = os.path.join(temp_support, "updates_v250")
            os.makedirs(active_dir, exist_ok=True)
            with open(os.path.join(active_dir, "active_payload.locked"), "w", encoding="utf-8") as handle:
                handle.write("keep")
            updater._save_state({
                "last_check": 0,
                "version": "2026-08-27-1-2.5.0-52",
                "update_dir": str(active_dir),
                "files": ["active_payload.locked"],
            })

            def fake_download_first(_urls, _timeout):
                return manifest_bytes, "harness://remote_manifest.json"

            def fake_download_verified(urls, _timeout, _expected_sha256=""):
                rel_path = next((path for path in payloads if any(url.endswith("/" + path) for url in urls)), None)
                _assert(rel_path is not None, f"unexpected update payload URL list: {urls}")
                return payloads[rel_path], f"harness://{rel_path}"

            updater._download_first = fake_download_first
            updater._download_verified = fake_download_verified

            result = updater.check_for_updates()
            _assert_equal(result.get("status"), "updated", "Windows portable update must complete without replacing the active directory")
            prepared = updater.get_prepared_update_info()
            prepared_dir = prepared["update_dir"]
            _assert(prepared_dir != active_dir, "Windows update must use a new payload directory")
            _assert(os.path.basename(prepared_dir).startswith("updates_v250_"), "Windows staged payload name must identify the v2.5 channel")
            _assert(os.path.exists(os.path.join(active_dir, "active_payload.locked")), "active Windows payload was modified during update")
            _assert(os.path.exists(os.path.join(prepared_dir, "Log_checker.py")), "Windows staged Log_checker.py is missing")
            _assert_equal(prepared.get("build"), CURRENT_RELEASE_BUILD, "Windows staged payload build mismatch")
            selected = desktop._select_prepared_update_candidate(
                [{
                    "update_dir": prepared_dir,
                    "build": prepared.get("build"),
                    "source": "windows-channel-state",
                }],
                bundled_build=53,
            )
            _assert(selected is not None, "Windows restart must see the staged build as a usable update")
            _assert_equal(selected.get("update_dir"), prepared_dir, "Windows restart selected the wrong payload directory")

            second = updater.check_for_updates()
            _assert_equal(second.get("status"), "up_to_date", "Windows staged payload must not download repeatedly")
    finally:
        updater.os.name = original_os_name
        updater._user_data_dir = original_user_data_dir
        updater._download_first = original_download_first
        updater._download_verified = original_download_verified


def test_build_scripts_clean_outputs() -> None:
    attributes = (ROOT / ".gitattributes").read_text(encoding="utf-8", errors="ignore")
    _assert("*.py text eol=lf" in attributes, "Git checkout must keep Python payloads on LF")
    _assert("*.json text eol=lf" in attributes, "Git checkout must keep JSON payloads on LF")
    _assert("*.jar binary" in attributes, "Git checkout must keep bundletool binary")
    _assert("*.keystore binary" in attributes, "Git checkout must keep keystore binary")
    mac_script = (ROOT / "build" / "macos" / "build_macos.sh").read_text(encoding="utf-8", errors="ignore")
    win_portable_script = (ROOT / "build" / "windows" / "build_portable.bat").read_text(encoding="utf-8", errors="ignore")
    win_installer_script = (ROOT / "build" / "windows" / "build_windows.bat").read_text(encoding="utf-8", errors="ignore")
    _assert("verify_update_manifest.py" in mac_script, "macOS build must verify update manifest hashes")
    _assert("verify_update_manifest.py" in win_portable_script, "Windows portable build must verify update manifest hashes")
    _assert("verify_update_manifest.py" in win_installer_script, "Windows installer build must verify update manifest hashes")
    _assert("python -m venv .venv" in win_portable_script, "Windows portable build must use the configured Python interpreter")
    _assert("python -m venv .venv" in win_installer_script, "Windows installer build must use the configured Python interpreter")
    _assert("python -m PyInstaller" in win_portable_script, "Windows portable build must invoke PyInstaller from the active environment")
    _assert("python -m PyInstaller" in win_installer_script, "Windows installer build must invoke PyInstaller from the active environment")
    _assert("python -m pip install -r requirements.txt" in win_portable_script, "Windows portable build must install dependencies into the active environment")
    _assert("python -m pip install -r requirements.txt" in win_installer_script, "Windows installer build must install dependencies into the active environment")

    mac_expected = [
        'rm -rf "dist/EventInspector.app"',
        'rm -f "dist/EventInspector.dmg"',
        'rm -rf "build/EventInspector"',
    ]
    for needle in mac_expected:
        _assert(needle in mac_script, f"build_macos.sh must clean stale artifact: {needle}")

    _assert('if [ -z "${MACOS_TARGET_ARCH:-}" ]; then' in mac_script, "macOS build must resolve a target architecture")
    _assert('arm64) MACOS_TARGET_ARCH="arm64"' in mac_script, "macOS build must support Apple Silicon")
    _assert('x86_64) MACOS_TARGET_ARCH="x86_64"' in mac_script, "macOS build must support Intel")
    _assert('--target-arch "$MACOS_TARGET_ARCH"' in mac_script, "macOS build must pass the target architecture")
    _assert('--exclude-module "markupsafe._speedups"' in mac_script, "macOS universal build must avoid the arm64-only MarkupSafe speedup")
    _assert('--add-data "Log_checker.py:."' in mac_script, "macOS build must package the bundled release marker")
    _assert('--add-data "sdk_check_presets.json:."' not in mac_script, "macOS build must keep SDK presets outside the app bundle")
    _assert('--add-data "package_log_presets.json:."' not in mac_script, "macOS build must keep Package Log presets outside the app bundle")
    _assert('--collect-submodules "androguard.core"' in mac_script, "macOS build must package manifest parser submodules")
    _assert('--collect-data "androguard"' in mac_script, "macOS build must package manifest parser data")
    _assert('--hidden-import "androguard.core.axml"' in mac_script, "macOS build must include AXMLPrinter explicitly")
    for service_asset in (
        "services_checker/app.py",
        "services_checker/axml_fallback.py",
        "services_checker/bundletool-all-1.18.1.jar",
        "services_checker/my-key.keystore",
    ):
        _assert(service_asset in mac_script, f"macOS build must package {service_asset}")
    _assert('--add-data "sdk_check_presets.json;."' not in win_portable_script, "Windows portable build must keep SDK presets outside the app bundle")
    _assert('--add-data "sdk_check_presets.json;."' not in win_installer_script, "Windows installer build must keep SDK presets outside the app bundle")
    _assert('--add-data "package_log_presets.json;."' not in win_portable_script, "Windows portable build must keep Package Log presets outside the app bundle")
    _assert('--add-data "package_log_presets.json;."' not in win_installer_script, "Windows installer build must keep Package Log presets outside the app bundle")
    _assert('--add-data "Log_checker.py;."' in win_portable_script, "Windows portable build must package the release source")
    _assert('--add-data "Log_checker.py;."' in win_installer_script, "Windows installer build must package the release source")
    _assert('--add-data "remote_update.py;."' in win_portable_script, "Windows portable build must package the updater source")
    _assert('--add-data "remote_update.py;."' in win_installer_script, "Windows installer build must package the updater source")
    _assert('verify_release_source.ps1' in win_portable_script, "Windows portable build must validate the release source")
    _assert('verify_release_source.ps1' in win_installer_script, "Windows installer build must validate the release source")
    _assert('verify_bundle.ps1' in win_portable_script, "Windows portable build must validate the built bundle")
    _assert('verify_bundle.ps1' in win_installer_script, "Windows installer build must validate the built bundle")
    _assert('--collect-submodules "androguard.core"' in win_portable_script, "Windows portable build must package manifest parser submodules")
    _assert('--collect-submodules "androguard.core"' in win_installer_script, "Windows installer build must package manifest parser submodules")
    _assert('--collect-data "androguard"' in win_portable_script, "Windows portable build must package manifest parser data")
    _assert('--collect-data "androguard"' in win_installer_script, "Windows installer build must package manifest parser data")
    _assert('--hidden-import "androguard.core.axml"' in win_portable_script, "Windows portable build must include AXMLPrinter explicitly")
    _assert('--hidden-import "androguard.core.axml"' in win_installer_script, "Windows installer build must include AXMLPrinter explicitly")
    for service_asset in (
        "services_checker\\app.py",
        "services_checker\\axml_fallback.py",
        "services_checker\\bundletool-all-1.18.1.jar",
        "services_checker\\my-key.keystore",
    ):
        _assert(service_asset in win_portable_script, f"Windows portable build must package {service_asset}")
        _assert(service_asset in win_installer_script, f"Windows installer build must package {service_asset}")
    spec_text = (ROOT / "EventInspector.spec").read_text(encoding="utf-8", errors="ignore")
    _assert("('sdk_check_presets.json', '.')" not in spec_text, "PyInstaller spec must keep SDK presets outside the app bundle")
    _assert("('package_log_presets.json', '.')" not in spec_text, "PyInstaller spec must keep Package Log presets outside the app bundle")
    _assert("('remote_update.py', '.')" in spec_text, "PyInstaller spec must package the updater source")
    _assert("collect_data_files('androguard')" in spec_text, "PyInstaller spec must collect manifest parser data")
    _assert("collect_submodules('androguard.core')" in spec_text, "PyInstaller spec must include manifest parser submodules")
    _assert("'androguard.core.axml'" in spec_text, "PyInstaller spec must include AXMLPrinter explicitly")
    _assert("('services_checker', 'services_checker')" not in spec_text, "PyInstaller spec must not package runtime upload files")
    for service_asset in (
        "services_checker/app.py",
        "services_checker/axml_fallback.py",
        "services_checker/bundletool-all-1.18.1.jar",
        "services_checker/my-key.keystore",
    ):
        _assert(service_asset in spec_text, f"PyInstaller spec must package {service_asset}")

    win_expected = [
        'if exist "dist\\EventInspector" rmdir /s /q "dist\\EventInspector"',
        'if exist "build\\EventInspector" rmdir /s /q "build\\EventInspector"',
    ]
    for needle in win_expected:
        _assert(needle in win_portable_script, f"build_portable.bat must clean stale artifact: {needle}")
        _assert(needle in win_installer_script, f"build_windows.bat must clean stale artifact: {needle}")
    _assert(
        'if exist "build\\windows\\Output" rmdir /s /q "build\\windows\\Output"' in win_installer_script,
        "build_windows.bat must clean stale installer output",
    )


def test_windows_release_build_version_contract() -> None:
    workflow = (ROOT / ".github" / "workflows" / "windows-build.yml").read_text(encoding="utf-8", errors="ignore")
    source_guard = (ROOT / "build" / "windows" / "verify_release_source.ps1").read_text(encoding="utf-8", errors="ignore")
    bundle_guard = (ROOT / "build" / "windows" / "verify_bundle.ps1").read_text(encoding="utf-8", errors="ignore")
    installer_script = (ROOT / "build" / "windows" / "build_windows.bat").read_text(encoding="utf-8", errors="ignore")
    iss_script = (ROOT / "build" / "windows" / "EventChecker.iss").read_text(encoding="utf-8", errors="ignore")
    smoke_source = (ROOT / "tools" / "windows_update_smoke.py").read_text(encoding="utf-8", errors="ignore")
    manifest_guard = (ROOT / "tools" / "verify_update_manifest.py").read_text(encoding="utf-8", errors="ignore")

    _assert('default: "main"' in workflow, "Windows workflow must default to the main source ref")
    _assert(
        "ref: ${{ github.event_name == 'workflow_dispatch' && inputs.source_ref || github.sha }}" in workflow
        or "ref: ${{ inputs.source_ref || 'main' }}" in workflow
        or "ref: ${{ inputs.source_ref || github.sha }}" in workflow,
        "Windows workflow must checkout the requested source ref",
    )
    _assert("Verify Portable ZIP version" in workflow, "Windows workflow must verify the portable ZIP")
    _assert("Verify Windows portable updater" in workflow, "Windows workflow must run the portable updater smoke test")
    _assert("python tools\\windows_update_smoke.py" in workflow, "Windows workflow must execute the Windows updater smoke test")
    _assert("sys.path.insert(0, str(ROOT))" in smoke_source, "Windows updater smoke must import the root updater from CI")
    _assert("EVENTINSPECTOR_WINDOWS_SMOKE_SIMULATE" in smoke_source, "Windows updater smoke must support local code-path testing")
    _assert("sha256" in manifest_guard and "update manifest: PASS" in manifest_guard, "release manifest hash guard is incomplete")
    _assert("verify_update_manifest.py" in smoke_source, "Windows updater smoke must verify manifest hashes")
    _assert("EventInspector-Windows-v${{ steps.release.outputs.release_version }}" in workflow, "Windows artifacts must be versioned")
    _assert('[switch]$PrintVersion' in source_guard, "Windows source guard must expose the resolved version")
    _assert(f'ExpectedSeries = "{RELEASE_SOURCE_SERIES}"' in source_guard, "Windows source guard must enforce the current series")
    _assert("$updateCode % 1000" in source_guard, "Windows installer version must use the display build (max 65535 per part)")
    _assert("$match.Groups['build'].Value" in source_guard, "Windows source guard must derive the build number from source")
    _assert("bundleMarker -ne $sourceMarker" in bundle_guard, "Windows bundle guard must reject stale bundled source")
    _assert('Resolve-BundleFile $BundleRoot "remote_update.py"' in bundle_guard, "Windows bundle guard must verify the updater source")
    _assert("EventInspector.exe" in bundle_guard, "Windows bundle guard must require the executable")
    _assert("-PrintVersion" in installer_script, "Windows installer must derive its version from the source")
    _assert("/DMyAppVersion=%EVENTINSPECTOR_RELEASE_VERSION%" in installer_script, "Inno Setup must receive the source version")
    _assert(
        f'#define MyAppVersion "{RELEASE_SOURCE_SERIES}.{RELEASE_SOURCE_BUILD}"' in iss_script,
        "Inno Setup fallback must match the current v2.5 release",
    )


def test_windows_update_http_smoke() -> None:
    """Run the same real-HTTP updater smoke used by the Windows release workflow."""
    smoke_path = ROOT / "tools" / "windows_update_smoke.py"
    environment = os.environ.copy()
    if os.name != "nt":
        environment["EVENTINSPECTOR_WINDOWS_SMOKE_SIMULATE"] = "1"
    completed = subprocess.run(
        [sys.executable, str(smoke_path)],
        cwd=str(ROOT),
        env=environment,
        capture_output=True,
        text=True,
        timeout=120,
    )
    output = (completed.stdout or "") + (completed.stderr or "")
    _assert_equal(completed.returncode, 0, f"Windows updater HTTP smoke failed:\n{output}")
    _assert("windows_update_smoke: PASS" in output, "Windows updater HTTP smoke did not report PASS")


def test_windows_update_recovery_script() -> None:
    script_path = ROOT / "tools" / "reset_update_state_windows.bat"
    text = script_path.read_text(encoding="utf-8", errors="ignore")
    _assert(
        f"TARGET_VERSION={CURRENT_RELEASE_VERSION}" in text,
        "windows recovery script must target the current release",
    )
    _assert('updates_%%C' in text and 'v250' in text, "windows recovery script must clear every update channel")
    _assert('Updates_2_5/remote_manifest.json' in text, "windows recovery script must target the v2.5 manifest")
    _assert('services_checker/bundletool-all-1.18.1.jar' in text, "windows recovery script must preserve the Services Checker payload")
    stale_scripts = sorted((ROOT / "tools").glob("bootstrap_windows_to_v*.bat"))
    _assert(not stale_scripts, f"remove stale Windows bootstrap scripts: {[p.name for p in stale_scripts]}")


def test_services_checker_bridge_contract() -> None:
    source = (ROOT / "Log_checker.py").read_text(encoding="utf-8")
    for payload_source in (source,):
        _assert("EVENTINSPECTOR_ALLOW_EXTERNAL_SERVICES_CHECKER" in payload_source, "bundled Services Checker source switch missing")
        _assert("_services_checker_external_sources_enabled" in payload_source, "bundled Services Checker source policy missing")
        _assert("EVENTINSPECTOR_SERVICES_COMMAND" in payload_source, "Services Checker command override missing")
        _assert("AndroidTool.command" in payload_source, "Drive launcher fallback missing")
        _assert("Androidchecker.cmd" in payload_source, "Windows Drive launcher fallback missing")
        _assert("SERVICES_CHECKER_APP_RELATIVE_PATH" in payload_source, "shared Drive app path resolver missing")
        _assert("_services_checker_uses_shared_keystore" in payload_source, "Drive keystore source check missing")
        _assert("force_drive_import" in payload_source, "stale Services Checker source must be bypassed")
        _assert("subprocess.Popen" in payload_source, "Services Checker launcher missing")
        _assert("_services_checker_ready" in payload_source, "Services Checker readiness check missing")
        _assert("_prepare_services_checker_runtime" in payload_source, "Services Checker bundle import preparation missing")
        _assert("_services_checker_resource_roots" in payload_source, "Services Checker resource layout resolver missing")
        _assert("_services_checker_bundled_resource_root" in payload_source, "Services Checker complete resource contract missing")
        _assert("EVENTINSPECTOR_BUNDLETOOL_PATH" in payload_source, "Services Checker bundletool path pin missing")
        _assert("SERVICES_CHECKER_REQUIRED_RESOURCES" in payload_source, "Services Checker required resource list missing")
        _assert('importlib.import_module("androguard.core.axml")' in payload_source, "Services Checker androguard preload missing")
        _assert("_services_checker_saved_host_path" in payload_source, "saved host override missing")
        _assert("/api/services-checker/host" in payload_source, "host replacement API missing")
        _assert("/api/services-checker/reload" in payload_source, "Services Checker reload API missing")
        _assert("servicesCheckerReloadBtn" not in payload_source, "obsolete Services Checker reload button must stay removed")
        _assert('id="servicesCheckerStatus"' in payload_source, "Services Checker status UI missing")
        _assert('id="servicesCheckerError"' in payload_source, "Services Checker error UI missing")
        _assert("Source: bundled with Event Inspector" not in payload_source, "obsolete Services Checker source label must stay removed")
        _assert("servicesCheckerReplaceHostBtn" not in payload_source, "host replacement UI must not be exposed in bundled mode")
        _assert('"services_checker", "app.py"' in payload_source, "bundled Services Checker fallback missing")

        file_candidates_start = payload_source.index("def _services_checker_file_candidates")
        command_candidates_start = payload_source.index("def _services_checker_command_candidates")
        file_candidates_source = payload_source[file_candidates_start:command_candidates_start]
        bundled_marker = 'candidates.append(os.path.join(SCRIPT_DIR, "services_checker", "app.py"))'
        external_marker = "if _services_checker_external_sources_enabled():"
        _assert(bundled_marker in file_candidates_source, "bundled Services Checker candidate missing")
        _assert(external_marker in file_candidates_source, "external Services Checker fallback must be opt-in")
        _assert(
            file_candidates_source.index(bundled_marker) < file_candidates_source.index(external_marker),
            "bundled Services Checker must be preferred over external sources",
        )

    windows_launcher = Path.home() / "Downloads" / "Androidchecker.cmd"
    if windows_launcher.exists():
        launcher_source = windows_launcher.read_text(encoding="utf-8", errors="ignore")
        _assert("Shared drives\\IndieZ - Tester" in launcher_source, "Windows launcher must resolve the shared Drive app")
        _assert("SERVICE_APP_PATH" in launcher_source, "Windows launcher override missing")

    service_source = (ROOT / "services_checker" / "app.py").read_text(encoding="utf-8")
    fallback_source = (ROOT / "services_checker" / "axml_fallback.py").read_text(encoding="utf-8")
    _assert("def _load_axml_printer()" in service_source, "Services Checker AXML retry loader is missing")
    _assert("def _load_fallback_axml_printer()" in service_source, "Services Checker dependency-free fallback loader is missing")
    _assert('importlib.import_module("androguard.core.axml")' in service_source, "Services Checker AXML import is not explicit")
    _assert("_live_remote_preset_payloads" in service_source, "Services Checker must keep the latest downloaded payload in memory")
    _assert("refreshed_digests" in service_source, "Services Checker must expose downloaded preset hashes")
    _assert("loaded_preset_files" in service_source, "Services Checker must expose the preset copy used by the response")
    _assert("preset_revision" in service_source, "Services Checker must expose a client-visible preset revision")
    _assert("class AXMLPrinter" in fallback_source, "Services Checker dependency-free AXML fallback is missing")
    _assert((ROOT / "services_checker" / "axml_fallback.py").is_file(), "Services Checker fallback file is missing")
    _assert(".container h2.text-xl" in service_source, "Services Checker typography override is missing")
    _assert(".results-section h3, .results-section h4 { font-size: 0.78rem" in service_source, "Services Checker result headings are too large")
    _assert(
        ".results-section p, .results-section li, .results-section .comparison-item { font-size: 0.68rem"
        in service_source,
        "Services Checker comparison rows are too large",
    )
    _assert("value.join('\\\\n')" in service_source, "bundled Services Checker newline escape is invalid")
    key_path = ROOT / "services_checker" / "my-key.keystore"
    _assert(key_path.is_file() and key_path.stat().st_size > 0, "bundled test keystore is missing")


def test_services_checker_resource_contract_is_platform_neutral() -> None:
    source = (ROOT / "Log_checker.py").read_text(encoding="utf-8")
    helper_start = source.index("def _services_checker_resource_roots")
    helper_end = source.index("def _prepare_services_checker_runtime")
    helper_source = source[helper_start:helper_end].lower()
    for forbidden in ("sys.platform", "platform.system", "os.name", '"darwin"', '"windows"'):
        _assert(forbidden not in helper_source, f"resource resolver must not infer platform from {forbidden}")

    previous_root = os.environ.get("EVENTINSPECTOR_BUNDLED_SERVICES_ROOT")
    previous_bundletool = os.environ.get("EVENTINSPECTOR_BUNDLETOOL_PATH")
    try:
        for layout in (
            Path("mac-artifact") / "Contents" / "Resources" / "services_checker",
            Path("windows-artifact") / "_internal" / "services_checker",
        ):
            with tempfile.TemporaryDirectory(prefix="eventchecker-resource-contract-") as temp_dir:
                resource_root = Path(temp_dir) / layout
                resource_root.mkdir(parents=True)
                (resource_root / "bundletool-all-1.18.1.jar").write_bytes(b"bundletool")
                (resource_root / "my-key.keystore").write_bytes(b"keystore")
                app_path = resource_root / "app.py"
                app_path.write_text("# test app\n", encoding="utf-8")
                os.environ["EVENTINSPECTOR_BUNDLED_SERVICES_ROOT"] = str(resource_root)
                os.environ.pop("EVENTINSPECTOR_BUNDLETOOL_PATH", None)

                resolved_root = lc._services_checker_bundled_resource_root(str(app_path))
                _assert_equal(
                    Path(resolved_root).resolve(),
                    resource_root.resolve(),
                    f"resource resolver must use the declared {layout} layout",
                )
                lc._prepare_services_checker_runtime(str(app_path))
                _assert_equal(
                    Path(os.environ["EVENTINSPECTOR_BUNDLED_SERVICES_ROOT"]).resolve(),
                    resource_root.resolve(),
                    "runtime must pin the complete resource root",
                )
                _assert_equal(
                    Path(os.environ["EVENTINSPECTOR_BUNDLETOOL_PATH"]).resolve(),
                    (resource_root / "bundletool-all-1.18.1.jar").resolve(),
                    "runtime must pin bundletool inside the same resource root",
                )
    finally:
        if previous_root is None:
            os.environ.pop("EVENTINSPECTOR_BUNDLED_SERVICES_ROOT", None)
        else:
            os.environ["EVENTINSPECTOR_BUNDLED_SERVICES_ROOT"] = previous_root
        if previous_bundletool is None:
            os.environ.pop("EVENTINSPECTOR_BUNDLETOOL_PATH", None)
        else:
            os.environ["EVENTINSPECTOR_BUNDLETOOL_PATH"] = previous_bundletool


def test_native_download_contract() -> None:
    source = (ROOT / "desktop_app.py").read_text(encoding="utf-8")
    configure_marker = "webview.settings['ALLOW_DOWNLOADS'] = True"
    _assert(configure_marker in source, "native WebView downloads must be enabled")
    configure_index = source.index("_configure_webview_downloads()")
    window_index = source.index("webview.create_window(")
    _assert(configure_index < window_index, "download setting must be applied before creating the WebView")

    service_path = ROOT / "services_checker" / "app.py"
    service_source = service_path.read_text(encoding="utf-8", errors="ignore")
    _assert("def _resolve_bundletool_path()" in service_source, "AAB converter bundletool resolver is missing")
    _assert("def _resolve_keystore_path()" in service_source, "AAB converter keystore resolver is missing")
    _assert(
        "bundletool_path = _resolve_bundletool_path()" in service_source,
        "AAB conversion must resolve bundletool at request time",
    )
    _assert(
        "final_ks_path = _resolve_keystore_path()" in service_source,
        "AAB conversion must resolve the keystore at request time",
    )
    _assert(
        "BUNDLETOOL_PATH" not in service_source[service_source.index("def convert_aab_to_apk"):service_source.index("@app.route('/download/<filename>')")],
        "AAB conversion route must not use the import-time bundletool path",
    )
    _assert(
        "def _cleanup_stale_conversion_artifacts()" in service_source,
        "AAB conversion must clean abandoned generated artefacts",
    )
    _assert(
        "_cleanup_stale_conversion_artifacts()" in service_source[service_source.index("def convert_aab_to_apk"):service_source.index("@app.route('/download/<filename>')")],
        "AAB conversion must clean abandoned artefacts before bundletool runs",
    )
    _assert(
        "_remove_generated_file(source_path)" in service_source,
        "Native APK save must remove the generated source after copying",
    )
    _assert("@app.route('/download/<filename>')" in service_source, "Services Checker download route is missing")
    _assert("as_attachment=True" in service_source, "Services Checker download route must return an attachment")
    _assert(
        "@app.route('/save_download/<filename>', methods=['POST'])" in service_source,
        "Services Checker native save route is missing",
    )
    _assert(
        "def _copy_generated_file_to_downloads" in service_source,
        "AAB conversion must provide a platform-native Downloads save helper",
    )
    conversion_start = service_source.index("def convert_aab_to_apk()")
    download_route_start = service_source.index("@app.route('/download/<filename>')")
    conversion_source = service_source[conversion_start:download_route_start]
    _assert(
        "def _write_zip_member_to_downloads" in service_source,
        "AAB conversion must have a direct Downloads writer",
    )
    _assert(
        "download_apk_path, saved_filename = _write_zip_member_to_downloads(" in conversion_source,
        "AAB conversion must write universal.apk directly to Downloads",
    )
    _assert(
        "'saved_to_downloads': True" in conversion_source,
        "AAB conversion response must confirm the direct Downloads save",
    )
    _assert(
        "session.setdefault('downloadable_files', {})[final_apk_filename]" not in conversion_source,
        "Final APK must not be staged in the Flask session download cache",
    )
    _assert(
        "final_apk_savelocation" not in conversion_source,
        "Final APK must not be staged in UPLOAD_FOLDER",
    )
    _assert(
        "'apk_download_url'" not in conversion_source,
        "AAB conversion must not fall back to a temporary browser download URL",
    )
    _assert(
        "const saved_to_downloads" not in service_source,
        "AAB conversion UI must require the direct Downloads result",
    )
    _assert(
        "APK saved directly to Downloads:" in service_source,
        "AAB conversion UI must show the direct Downloads result",
    )


def test_gradle_comparison_hides_unlisted_preset_rows() -> None:
    service_source = (ROOT / "services_checker" / "app.py").read_text(encoding="utf-8", errors="ignore")
    _assert(
        'if (archiveType !== "Gradle") {' in service_source,
        "Gradle comparison must hide mapped libraries outside the selected preset",
    )
    _assert(
        "INFO (Found in ' + archiveType + ', not in expected list)" in service_source,
        "non-Gradle comparisons must retain informational unlisted-library rows",
    )
    _assert(
        "gradle_mapping = _load_gradle_lib_mapping()" in service_source
        and "found_versions = scan_gradle_for_versions(gradle_content, gradle_mapping)" in service_source,
        "Gradle scanner must continue scanning the complete loaded mapping",
    )


def test_dependencies_check_report_and_presets() -> None:
    """Dependencies check: resolved versions from `gradle dependencies`, Adapter/Native columns, Removed rows."""
    service_path = ROOT / "services_checker" / "app.py"
    spec = importlib.util.spec_from_file_location("eventinspector_services_dependencies", service_path)
    module = importlib.util.module_from_spec(spec)
    sys.modules["eventinspector_services_dependencies"] = module
    try:
        spec.loader.exec_module(module)
        report_text = "\n".join([
            "===== :unityLibrary dependencies =====",
            "releaseRuntimeClasspath - Resolved configuration for runtime for variant: release",
            "+--- com.example:only-in-library:1.0.0",
            "",
            "===== :launcher dependencies =====",
            "debugRuntimeClasspath - Resolved configuration for runtime for variant: debug",
            "+--- com.example:debug-only:9.9.9",
            "",
            "releaseRuntimeClasspath - Resolved configuration for runtime for variant: release",
            "+--- project :unityLibrary",
            "|    +--- com.unity3d.ads-mediation:vungle-adapter:5.19.0",
            "|    |    \\--- com.vungle:vungle-ads:7.8.0 -> 7.8.1",
            "|    +--- com.google.firebase:firebase-installations:17.0.1 -> 20.0.0 (*)",
            "|    +--- net.kidoz.sdk:kidoz-android-native:[11.0.0,12.0.0) -> 11.0.0",
            "|    +--- com.android.billingclient:billing:{strictly 9.1.0} -> 9.1.0 (c)",
            "|    +--- com.android.billingclient:billing:9.0.0 -> 9.1.0 (*)",
            "|    +--- com.android.support:support-v4:25.3.1 -> androidx.legacy:legacy-support-v4:1.0.0 (*)",
            "|    \\--- com.yandex.android:mobileads:8.6.0 (c)",
            "+--- :AdvertyUnityPlugin",
            "",
        ])
        report = module.parse_gradle_dependencies_report(report_text)
        found = report["found"]
        _assert_equal(report["project"], ":launcher", "Dependencies check must read the app module")
        _assert("com.example:debug-only" not in found and "com.example:only-in-library" not in found,
                "Dependencies check must read only the launcher release runtime classpath")
        _assert_equal(found.get("com.vungle:vungle-ads"), ["7.8.1"], "resolved version must win over the declared one")
        _assert_equal(found.get("com.google.firebase:firebase-installations"), ["20.0.0"], "(*) rows keep the resolved version")
        _assert_equal(found.get("net.kidoz.sdk:kidoz-android-native"), ["11.0.0"], "version ranges use the resolved version")
        _assert_equal(found.get("com.android.billingclient:billing"), ["9.1.0"], "billing must resolve to 9.1.0")
        _assert_equal(found.get("androidx.legacy:legacy-support-v4"), ["1.0.0"], "support library relocation must map to androidx")
        _assert("com.yandex.android:mobileads" not in found, "constraint (c) rows must not count as present libraries")
        _assert(":AdvertyUnityPlugin" in report["modules"] and ":unityLibrary" in report["modules"], "local modules must be listed")

        mapping = module._normalize_dependencies_lib_mapping({
            "Liftoff Monetization (vungle)": {"adapter": "com.unity3d.ads-mediation:vungle-adapter", "native": "com.vungle:vungle-ads"},
            "Yandex": {"native": "com.yandex.android:mobileads"},
            "myTarget (VK Ads)": {"adapter": "com.unity3d.ads-mediation:mytarget-adapter"},
            "Google Billing": "com.android.billingclient:billing",
            "Firebase Installations": {"native": "com.google.firebase:firebase-installations", "unity": "com.example:installations-unity"},
        })
        expected = "\n".join([
            "ID\tAds Network\tAdapter\tNative\tUnity_plugin",
            "11\tLiftoff Monetization (vungle)\t5.19.0\t7.8.2",
            "24\tYandex\t\tRemoved",
            "16\tmyTarget (VK Ads)\tRemoved\tRemoved",
            "91\tGoogle Billing\t9.1.0\t",
            "73\tFirebase Installations\t\t20.0.0\t1.0.0",
        ])
        results = module.compare_dependencies_report(report, expected, mapping)
        by_id = {row["id"]: row for row in results}
        _assert_equal([row["id"] for row in results], ["11", "24", "16", "91", "73"], "results must keep the sheet IDs in input order")
        columns = {(row["id"], check["column"]): check["status"] for row in results for check in row["checks"]}
        _assert_equal(columns.get(("11", "Adapter")), "PASSED", "matching adapter must pass")
        _assert_equal(columns.get(("11", "Native")), "FAILED", "different native version must fail")
        _assert_equal(by_id["11"]["status"], "FAILED", "a row with one failed column must be FAILED")
        _assert_equal(by_id["24"]["status"], "PASSED", "Removed passes when only a constraint mentions the library")
        _assert_equal(columns.get(("16", "Adapter")), "PASSED", "Removed passes when the library is absent")
        _assert_equal(by_id["16"]["status"], "NO MAPPING", "a column without a mapped library marks the row NO MAPPING")
        _assert_equal(by_id["91"]["status"], "PASSED", "a plain mapping string applies to the column")
        _assert_equal(columns.get(("73", "Unity_plugin")), "FAILED", "the Unity_plugin column must be checked too")

        apk_mapping = module._normalize_dependencies_lib_mapping({
            "AppMetrica Unity": {"unity": "apk:Appmetrica Unity version"},
            "Target SDK Version": {"adapter": "manifest:Target SDK Version"},
            "com.google.play.assetdelivery": {"unity": "apk:Google Play Asset Delivery (Unity)"},
            "Facebook SDK": {"unity": "module:facebook-android-wrapper"},
        })
        apk = {
            "values": {"Appmetrica Unity version": "unity-6.10.0", "Google Play Asset Delivery (Unity)": "1.9.5#2"},
            "attributes": {"Target SDK Version": "35"},
            "permissions": ["android.permission.INTERNET", "com.example.game.permission.C2D_MESSAGE", "android.permission.CAMERA"],
            "package": "com.example.game",
        }
        apk_expected = "\n".join([
            "85\tcom.google.play.assetdelivery\t\t\t1.9.5",
            "88\tFacebook SDK\t\t\t19.0.1",
            "89\tAppMetrica Unity\t\t\t6.10.0",
            "97\tTarget SDK Version\t36",
            "106\tandroid.permission.INTERNET,",
            "107\tandroid.permission.VIBRATE,",
            "118\t{{PACKAGE_NAME}}.permission.C2D_MESSAGE",
        ])
        modules_report = {"found": {}, "modules": [":facebook-android-wrapper-19.0.1", ":unityLibrary"]}
        apk_rows = {row["id"]: row["status"] for row in module.compare_dependencies_report(modules_report, apk_expected, apk_mapping, apk)}
        _assert_equal(apk_rows.get("85"), "PASSED", "APK Meta-INF '1.9.5#2' must match 1.9.5")
        _assert_equal(apk_rows.get("88"), "PASSED", "a local module version (facebook-android-wrapper-19.0.1) must be read")
        _assert_equal(apk_rows.get("89"), "PASSED", "AppMetrica 'unity-6.10.0' must match 6.10.0")
        _assert_equal(apk_rows.get("97"), "FAILED", "a different manifest value must fail")
        _assert_equal(apk_rows.get("106"), "PASSED", "a permission in the APK must pass")
        _assert_equal(apk_rows.get("107"), "FAILED", "a permission missing from the APK must fail")
        _assert_equal(apk_rows.get("118"), "PASSED", "{{PACKAGE_NAME}} must resolve to the APK package")
        _assert_equal(module.dependencies_extra_permissions(apk_expected, apk), ["android.permission.CAMERA"],
                      "APK permissions without a sheet row must be listed")
        no_apk_rows = {row["id"] for row in module.compare_dependencies_report(modules_report, apk_expected, apk_mapping, None)}
        _assert_equal(no_apk_rows, {"88"}, "without an APK, APK-only rows must be skipped (left empty in the copied status)")

        # "SDK Check" rows (sheet column Auto): Init status from the game log.
        init_expected = "\n".join([
            "ID\tAds Network\tAdapter\tNative\tUnity_plugin\tAuto",
            "11\tLiftoff Monetization (vungle)\t5.19.0\t7.8.1\t\tSDK Check",
            "58\tAdverty\t5.3.1\t\t\tSDK Check",
            "59\tGadsme\t1.13.0\t\t\tSDK Check",
            "26\tAscendx\t1.1.0\t1.24.0\t\tGradle",
        ])
        _assert_equal(
            module.dependencies_init_sdk_text(init_expected),
            "Ads Network\tAdapter\tNative\nLiftoff Monetization (vungle)\t5.19.0\t7.8.1\nAdverty\t5.3.1\t\nGadsme\t1.13.0\t",
            "only the SDK Check rows go to the SDK Check engine",
        )
        init_mapping = module._normalize_dependencies_lib_mapping({
            "Liftoff Monetization (vungle)": {"adapter": "com.unity3d.ads-mediation:vungle-adapter", "native": "com.vungle:vungle-ads"},
            "Ascendx": {"adapter": "com.example:ascendx-adapter", "native": "com.example:ascendx"},
        })
        init_report = {"found": {
            "com.unity3d.ads-mediation:vungle-adapter": ["5.19.0"], "com.vungle:vungle-ads": ["7.8.1"],
            "com.example:ascendx-adapter": ["1.1.0"], "com.example:ascendx": ["1.24.0"],
        }, "modules": []}
        init = {"networks": {
            "liftoffmonetizationvungle": {
                "adapter": {"expected": "5.19.0", "actual": "5.19.0", "status": "PASSED"},
                "native": {"expected": "7.8.1", "actual": "7.8.0", "status": "FAILED"},
            },
            "adverty": {"adapter": {"expected": "5.3.1", "actual": "5.3.1", "status": "PASSED"}},
        }}
        init_rows = {row["id"]: row for row in module.compare_dependencies_report(init_report, init_expected, init_mapping, None, init)}
        _assert_equal(init_rows["11"]["file_status"], "PASSED", "the file check of an SDK Check row still runs")
        _assert_equal(init_rows["11"]["init"]["status"], "FAILED", "a different version in the game log fails the init")
        _assert_equal(init_rows["11"]["status"], "FAILED", "init FAILED must turn the sheet status FAILED")
        _assert_equal(init_rows["58"]["status"], "PASSED", "a row checked only by the log takes the init status")
        _assert_equal(init_rows["59"]["init"]["status"], "CHECKING", "an SDK not printed yet stays CHECKING, still listed")
        _assert_equal(init_rows["59"]["status"], "CHECKING", "a log-only row waiting for the log is CHECKING")
        _assert(init_rows["26"]["init"] is None and init_rows["26"]["status"] == "PASSED",
                "rows not marked SDK Check have no Init status")
        _assert_equal(module.combine_dependency_status("PASSED", {"status": "CHECKING"}), "PASSED",
                      "init still CHECKING keeps the file status")
        no_init = {row["id"] for row in module.compare_dependencies_report(init_report, init_expected, init_mapping, None, None)}
        _assert_equal(no_init, {"11", "26"}, "without the game log, log-only rows are not listed")

        # The SDK Check engine driven by the Dependencies tab (main app).
        client = lc.app.test_client()
        with lc.lock:
            saved = (lc.sdk_check_active, dict(lc.dependencies_log_state), lc.connected_devices_info)
            lc.connected_devices_info = [{"id": "R5HARNESS", "name": "SS Harness", "platform": "android"}]
        try:
            started = client.post("/api/dependencies-log/start", json={
                "sdk_text": "Ads Network\tAdapter\tNative\nAdverty\t5.3.1\t\nGadsme\t1.13.0\t",
            }).get_json()
            _assert(started["active"], "start must run the SDK Check engine")
            networks = started["devices"]["R5HARNESS"]["networks"]
            _assert_equal(networks["Adverty"]["adapter"]["status"], "CHECKING", "nothing printed yet must be CHECKING")
            lc._process_sdk_check_line("I/Unity: AdvertySDK 5.3.1 initialized", "R5HARNESS")
            lc._process_sdk_check_line("I/Unity: Gadsme sdk version: 1.12.0", "R5HARNESS")
            status = client.get("/api/dependencies-log/status").get_json()["devices"]["R5HARNESS"]["networks"]
            _assert_equal(status["Adverty"]["adapter"]["status"], "PASSED", "printed expected version must pass")
            _assert_equal(status["Gadsme"]["adapter"]["status"], "FAILED", "printed different version must fail")
            again = client.post("/api/dependencies-log/start", json={
                "sdk_text": "Ads Network\tAdapter\tNative\nAdverty\t5.3.1\t\nGadsme\t1.13.0\t",
            }).get_json()["devices"]["R5HARNESS"]["networks"]
            _assert_equal(again["Adverty"]["adapter"]["status"], "PASSED", "a refresh with the same rows must keep results")
            other_page = client.post("/api/dependencies-log/start", json={
                "sdk_text": "Ads Network\tAdapter\tNative\nAdverty\t5.3.0\t\nUnityAds\t4.12.0\t4.12.0",
            }).get_json()["devices"]["R5HARNESS"]["networks"]
            _assert_equal(other_page["Adverty"]["adapter"]["status"], "PASSED",
                          "a refresh from another page with other rows must not restart the check")
            cleared =client.post("/api/dependencies-log/start", json={
                "sdk_text": "Ads Network\tAdapter\tNative\nAdverty\t5.3.1\t\nGadsme\t1.13.0\t", "clear": True,
            }).get_json()["devices"]["R5HARNESS"]["networks"]
            _assert_equal(cleared["Adverty"]["adapter"]["status"], "CHECKING", "clear must restart the check")
            crash_text = "Ads Network\tAdapter\tNative\nFirebase Crashlytics\t\t21.1.0"
            client.post("/api/dependencies-log/start", json={"sdk_text": crash_text, "clear": True})
            with lc.lock:
                saved_target = lc.target_package_name
                lc.target_package_name = "com.previous.game"
            try:
                lc._process_sdk_check_line(
                    "I/FirebaseCrashlytics: Initializing Firebase Crashlytics 19.4.0 for com.previous.game", "R5HARNESS")
            finally:
                with lc.lock:
                    lc.target_package_name = saved_target
            old_game = client.get("/api/dependencies-log/status").get_json()["devices"]["R5HARNESS"]["networks"]
            _assert_equal(old_game["Firebase Crashlytics"]["native"]["actual"], "19.4.0", "previous game's Crashlytics was read")
            fresh = client.post("/api/dependencies-log/start", json={"sdk_text": crash_text, "clear": True}).get_json()
            fresh_crash = fresh["devices"]["R5HARNESS"]["networks"]["Firebase Crashlytics"]["native"]
            _assert_equal((fresh_crash["actual"], fresh_crash["status"]), ("", "CHECKING"),
                          "a new analysis must not show the previous game's Crashlytics version")
        finally:
            lc.stop_sdk_check()
            with lc.lock:
                lc.sdk_check_active = saved[0]
                lc.dependencies_log_state.clear()
                lc.dependencies_log_state.update(saved[1])
                lc.connected_devices_info = saved[2]

        class FakeInitResponse:
            def raise_for_status(self):
                return None

            def json(self):
                return {"active": True, "connected": ["A", "B"], "devices": {
                    "A": {"name": "A", "networks": {"Adverty": {"adapter": {"expected": "5.3.1", "actual": "", "status": "CHECKING"}}}},
                    "B": {"name": "B", "networks": {"Adverty": {"adapter": {"expected": "5.3.1", "actual": "5.3.1", "status": "PASSED"}}}},
                }}

        original_requests_post = module.requests.post
        module.requests.post = lambda url, json=None, timeout=0: FakeInitResponse()
        try:
            fetched = module.fetch_dependencies_init("x", "http://127.0.0.1:1")
        finally:
            module.requests.post = original_requests_post
        _assert_equal(fetched["networks"]["adverty"]["adapter"]["status"], "PASSED",
                      "with several devices a result beats CHECKING")
        _assert(module.fetch_dependencies_init("x", "")["error"] or os.environ.get("EVENTINSPECTOR_MAIN_URL"),
                "without the main app URL the init check must report an error, not crash")
        service_source = service_path.read_text(encoding="utf-8")
        _assert("function dependencyComment(row)" in service_source and "'\\\\t' + sheetCell(dependencyComment(row))" in service_source,
                "Copy must give Status and Comment as two columns")
        # A Gradle row whose adapter the game log also reports (MAX health events).
        max_mapping = module._normalize_dependencies_lib_mapping({
            "Mobilefuse - MAX": {"adapter": "com.applovin.mediation:mobilefuse-adapter",
                                 "native": "com.mobilefuse.sdk:mobilefuse-sdk-core", "init": ["adapter"]},
        })
        max_expected = "43\tMobilefuse - MAX\t1.13.1.0\t1.13.1\t\tGradle"
        _assert_equal(module.dependencies_init_sdk_text(max_expected, max_mapping),
                      "Ads Network\tAdapter\tNative\nMobilefuse - MAX\t1.13.1.0\t",
                      "a mapping init column sends only that column to the game log check")
        max_init = {"networks": {"mobilefusemax": {"adapter": {"expected": "1.13.1.0", "actual": "1.13.1.0", "status": "PASSED"}}}}
        max_row = module.compare_dependencies_report(
            {"found": {"com.applovin.mediation:mobilefuse-adapter": ["1.13.1.0"], "com.mobilefuse.sdk:mobilefuse-sdk-core": ["1.13.1"]}, "modules": []},
            max_expected, max_mapping, None, max_init)[0]
        _assert_equal((max_row["file_status"], max_row["init"]["status"], max_row["status"]), ("PASSED", "PASSED", "PASSED"),
                      "Mobilefuse - MAX gets an Init status from the MAX log")
        with lc.lock:
            saved_devices = lc.connected_devices_info
            lc.connected_devices_info = [{"id": "R5MAX", "name": "SS MAX", "platform": "android"}]
        try:
            lc.sdk_check({"text": "Ads Network\tAdapter\tNative\nMobilefuse - MAX\t1.13.1.0\t"})
            lc._process_sdk_check_line(
                "17:54:55.026 AppLovinSdk [HealthEventsReporter] Reporting signal_collection_success with extra "
                "parameters collection [{duration_ms=27, ad_format=REWARDED, ad_unit_id=4a41b8f68b748e7d, "
                "adapter_version=1.13.1.0, network_name=MOBILEFUSE_BIDDING, "
                "adapter_class=com.applovin.mediation.adapters.MobileFuseMediationAdapter}]",
                "R5MAX",
            )
            with lc.lock:
                max_live = lc._dependencies_init_results()["R5MAX"]["networks"]
            _assert_equal(max_live["Mobilefuse - MAX"]["adapter"]["status"], "PASSED",
                          "MOBILEFUSE_BIDDING health event must give the Mobilefuse - MAX adapter version")
        finally:
            lc.stop_sdk_check()
            with lc.lock:
                lc.connected_devices_info = saved_devices

        order_expected = "\n".join([
            "59\tAdverty\t5.3.0\t\t\tSDK Check",
            "60\tGadsme\t1.13.0\t\t\tSDK Check",
            "60\tAudioMob\t10.2.3\t\t\tSDK Check",
            "76\tFirebase Performance Monitoring Plugin\t2.0.2\t\t\tGitlab",
            "53\tYandex - MAX\tSkip\t\t\tGradle",
        ])
        order_rows = module.compare_dependencies_report(None, order_expected, {}, None, {"networks": {}})
        _assert_equal([(row["id"], row["name"], row["status"]) for row in order_rows],
                      [("59", "Adverty", "CHECKING"), ("60", "Gadsme", "CHECKING"), ("60", "AudioMob", "CHECKING"),
                       ("53", "Yandex - MAX", "NOT TEST")],
                      "repeated IDs are kept apart; Gitlab rows are not checked; an all-Skip row is NOT TEST")
        renamed = module._normalize_dependencies_lib_mapping(
            {"Voodoo - MAX": {"adapter": "com.applovin.mediation:helix-adapter|io.adn:adn-applovin-adapter"}})
        for found_artifact in ("io.adn:adn-applovin-adapter", "com.applovin.mediation:helix-adapter"):
            renamed_row = module.compare_dependencies_report(
                {"found": {found_artifact: ["4.29.3.1"]}, "modules": []},
                "52\tVoodoo - MAX\t4.29.3.1\t\t\tGradle", renamed, None, None)[0]
            _assert_equal(renamed_row["status"], "PASSED", f"Voodoo - MAX must be found as {found_artifact}")
        skip_init = "50\tYandex - MAX\tSkip\t\t\tSDK Check"
        _assert_equal(module.dependencies_init_sdk_text(skip_init), "", "Skip must not be sent to the game log check")
        skip_row = module.compare_dependencies_report(None, skip_init, {}, None, {"networks": {}})
        _assert_equal([(row["status"], row["init"]) for row in skip_row], [("NOT TEST", None)],
                      "an SDK Check row with Skip is NOT TEST, never CHECKING / empty")
        _assert_equal(skip_row[0]["values"]["Adapter"], "Skip", "the table must show the sheet value Skip")
        # Game without in-play / audio ads: Adverty, Gadsme, AudioMob, Odeeo -> NOT TEST, N/A, no comment.
        ia_expected = "\n".join([
            "56\tAdverty\t5.3.0\t\t\tSDK Check", "57\tGadsme\t1.13.0\t\t\tSDK Check",
            "58\tAudioMob\t10.2.3\t\t\tSDK Check", "59\tOdeeo\t3.10.0\t\t\tGradle",
            "60\tAdjust\t\t5.8.0\t\tSDK Check",
        ])
        ia_mapping = {"Odeeo": {"adapter": "io.odeeo:odeeo-sdk"}, "Adjust": {"native": "com.adjust.sdk:adjust-android"}}
        _assert_equal(module.dependencies_init_sdk_text(ia_expected, ia_mapping, include_inplay_audio=False),
                      "Ads Network\tAdapter\tNative\nAdjust\t\t5.8.0",
                      "without Inplay + Audio only the other rows go to the game log check")
        ia_rows = {row["name"]: row for row in module.compare_dependencies_report(
            {"found": {"com.adjust.sdk:adjust-android": ["5.8.0"]}, "modules": []},
            ia_expected, ia_mapping, None, {"networks": {}}, include_inplay_audio=False)}
        for ia_name in ("Adverty", "Gadsme", "AudioMob", "Odeeo"):
            ia_row = ia_rows[ia_name]
            _assert_equal((ia_row["status"], ia_row["init"], ia_row["checks"], ia_row["values"]["Adapter"]),
                          ("NOT TEST", None, [], "N/A"), f"{ia_name} must be NOT TEST / N/A without Inplay + Audio")
        _assert_equal(ia_rows["Adjust"]["init"]["status"], "CHECKING", "other rows still run normally")
        with_ia = {row["name"]: row["status"] for row in module.compare_dependencies_report(
            {"found": {"io.odeeo:odeeo-sdk": ["3.10.0"]}, "modules": []}, ia_expected, ia_mapping, None, {"networks": {}})}
        _assert_equal((with_ia["Odeeo"], with_ia["Adverty"]), ("PASSED", "CHECKING"),
                      "with Inplay + Audio ticked the four rows run as usual")
        _assert('name="include_inplay_audio"' in service_source and "row.excluded" in service_source,
                "the Inplay + Audio checkbox must reach the check and the live refresh")
        not_yet = "\n".join(["59\tAdverty\tChưa có\t\t\tSDK Check", "61\tOdeeo\tchưa  có\t\t\tGradle"])
        _assert_equal(module.dependencies_init_sdk_text(not_yet), "", "Chưa có must not be sent to the game log check")
        not_yet_rows = module.compare_dependencies_report(
            {"found": {}, "modules": []}, not_yet, {"Odeeo": {"adapter": "io.odeeo:odeeo-sdk"}}, None, {"networks": {}})
        _assert_equal([(row["id"], row["status"], row["skipped"]) for row in not_yet_rows],
                      [("59", "NOT TEST", "Chưa có"), ("61", "NOT TEST", "chưa  có")],
                      "Chưa có (game without the SDK yet) is NOT TEST with that text as comment")
        live_client = module.app.test_client()
        original_fetch = module.fetch_dependencies_init
        fetch_calls = []

        def _fake_fetch(*args, **kwargs):
            fetch_calls.append(bool(kwargs.get("clear")))
            return {"networks": {}, "devices": [], "connected": [], "active": True, "paused": False, "error": ""}

        module.fetch_dependencies_init = _fake_fetch
        try:
            live_client.post("/analyze_dependencies", data={
                "expected_versions": "13\tFirebase Crashlytics\t\t21.1.0\t\tSDK Check", "use_sdk_log": "1"})
            _assert_equal(fetch_calls, [True], "a new analysis must restart the game log check (no previous game's versions)")
            fetch_calls.clear()
            live = live_client.post("/dependencies_log/results", data={
                "expected_versions": skip_init + "\n59\tAdverty\t5.3.0\t\t\tSDK Check",
                "include_inplay_audio": "1"}).get_json()
            live_without = live_client.post("/dependencies_log/results", data={
                "expected_versions": skip_init + "\n59\tAdverty\t5.3.0\t\t\tSDK Check"}).get_json()
        finally:
            module.fetch_dependencies_init = original_fetch
        _assert_equal(fetch_calls, [False, False], "the live refresh must keep the versions already read")
        _assert_equal([row["name"] for row in live["rows"]], ["Adverty"],
                      "the live refresh must not bring a Skip row back to CHECKING")
        _assert_equal(live_without["rows"], [], "without Inplay + Audio the live refresh skips Adverty")
        _assert("row.init_finished || row.skipped" in service_source, "the page must not refresh skipped rows")
        _assert('id="dependencies_include_inplay_audio" value="1">' in service_source
                and "let dependenciesIncludeInplayAudio = false;" in service_source,
                "Inplay + Audio must be unticked by default")
        _assert("Show only FAILED / NO MAPPING / CHECKING" in service_source
                and "row.status !== 'PASSED' || (row.init && row.init.status !== 'PASSED')" in service_source,
                "the FAILED-only filter also keeps rows whose Init is still CHECKING")
        _assert("const init = clear ? updated.get(key) : keepDependencyInitResults(row.init, updated.get(key));"
                in service_source, "a live refresh must keep the versions already read")
        _run_keep_dependency_init_in_js(service_source)
        _run_dependency_comment_in_js(live_client.get("/").get_data(as_text=True))
        _assert("const order = data.expected_rows || rows;" in service_source,
                "Copy must follow the preset (sheet) row order")
        _assert("title=\"Not an SDK Check row: no init check\">N/A</td>" in service_source,
                "rows not checked by the game log must show N/A in Init status")
    finally:
        sys.modules.pop("eventinspector_services_dependencies", None)

    presets = json.loads((ROOT / "services_checker" / "dependencies_check_presets.json").read_text(encoding="utf-8"))
    mapping = module._normalize_dependencies_lib_mapping(
        json.loads((ROOT / "services_checker" / "dependencies_lib_mapping.json").read_text(encoding="utf-8"))
    )
    for preset_name, preset in presets.items():
        _assert_equal(preset.get("platform"), "android", f"{preset_name} Dependencies preset must be Android")
        seen_rows = set()
        for row_id, name, values, auto in module._dependency_expected_rows("\n".join(preset.get("lines") or [])):
            # The sheet may skip or repeat IDs (C-193 has two rows "60"): rows are
            # identified by ID + name and copied in sheet order.
            _assert(row_id.isdigit() and (row_id, name) not in seen_rows, f"{preset_name}: {name} needs a sheet ID")
            seen_rows.add((row_id, name))
            if auto.strip().casefold() in module.NOT_CHECKED_AUTO:
                continue
            for (column, _label), value in zip(module.DEPENDENCY_COLUMNS, values):
                if value and value.casefold() != "skip" and not module._is_init_row(auto):
                    _assert(column in mapping.get(name, {}), f"{preset_name}: no {column} library mapped for {name}")



def _run_dependency_comment_in_js(html: str) -> None:
    """Comment: bulleted lines, file checks first, Init checks next; Copy quotes that cell."""
    if not shutil.which("osascript"):
        return
    start = html.index("function dependencyComment(row) {")
    js = html[start:html.index("// A version already read from the game log stays", start)]
    script = js + """
var row = {status: 'FAILED', checks: [
  {column: 'Adapter', status: 'FAILED', actual: '5.15.0', expected: '5.16.0', source: 'Gradle'},
  {column: 'Native', status: 'FAILED', actual: '6.2.0', expected: '6.3.0', source: 'Gradle'}],
  init: {status: 'FAILED', checks: [
  {column: 'Adapter', status: 'FAILED', actual: '5.15.0', expected: '5.16.0'},
  {column: 'Native', status: 'FAILED', actual: '6.2.0', expected: '6.3.0'}]}};
var fileOnly = {status: 'FAILED', checks: [{column: 'Native', status: 'FAILED', actual: '1.21.1', expected: '1.21.2', source: 'Gradle'}]};
JSON.stringify({both: dependencyComment(row), cell: sheetCell(dependencyComment(row)),
                single: dependencyComment(fileOnly), singleCell: sheetCell(dependencyComment(fileOnly))});
"""
    with tempfile.NamedTemporaryFile("w", suffix=".js", delete=False, encoding="utf-8") as handle:
        handle.write(script)
    try:
        proc = subprocess.run(["osascript", "-l", "JavaScript", handle.name], capture_output=True, text=True, timeout=30)
    finally:
        os.unlink(handle.name)
    _assert(proc.returncode == 0, f"dependencyComment JS failed: {proc.stderr.strip()[:300]}")
    result = json.loads(proc.stdout.strip())
    _assert_equal(result["both"],
                  "• Adapter: found 5.15.0, expected 5.16.0; Native: found 6.2.0, expected 6.3.0\n"
                  "• Init Adapter: game log shows 5.15.0, expected 5.16.0; Init Native: game log shows 6.2.0, expected 6.3.0",
                  "bulleted: file checks on one line, Init checks on the next")
    _assert(result["cell"].startswith('"• Adapter:') and result["cell"].endswith('6.3.0"'),
            "a two-line comment is quoted so it stays in one sheet cell")
    _assert_equal((result["single"], result["singleCell"]), ("• Native: found 1.21.1, expected 1.21.2",) * 2,
                  "a one-line comment gets a bullet and is not quoted")


def _run_keep_dependency_init_in_js(source: str) -> None:
    """A PASSED/FAILED Init column never goes back to CHECKING on a live refresh."""
    if not shutil.which("osascript"):
        return
    start = source.index("function keepDependencyInitResults(previous, next) {")
    js = source[start:source.index("function stopDependenciesLogPolling() {")]
    script = js + """
var prev = {status: 'CHECKING', checks: [{column: 'Adapter', status: 'PASSED', actual: '5.3.0'},
                                         {column: 'Native', status: 'CHECKING', actual: ''}]};
var wiped = {status: 'CHECKING', checks: [{column: 'Adapter', status: 'CHECKING', actual: ''},
                                          {column: 'Native', status: 'CHECKING', actual: ''}]};
var done = {status: 'PASSED', checks: [{column: 'Adapter', status: 'CHECKING', actual: ''},
                                       {column: 'Native', status: 'PASSED', actual: '4.1'}]};
JSON.stringify({wiped: keepDependencyInitResults(prev, wiped), done: keepDependencyInitResults(prev, done),
                empty: keepDependencyInitResults(prev, {status: 'CHECKING', checks: []})});
"""
    with tempfile.NamedTemporaryFile("w", suffix=".js", delete=False, encoding="utf-8") as handle:
        handle.write(script)
    try:
        proc = subprocess.run(["osascript", "-l", "JavaScript", handle.name], capture_output=True, text=True, timeout=30)
    finally:
        os.unlink(handle.name)
    _assert(proc.returncode == 0, f"keepDependencyInitResults JS failed: {proc.stderr.strip()[:300]}")
    result = json.loads(proc.stdout.strip())
    _assert_equal([c["status"] for c in result["wiped"]["checks"]], ["PASSED", "CHECKING"],
                  "a refresh that comes back CHECKING must keep the PASSED column")
    _assert_equal(result["done"]["status"], "PASSED", "both columns read: the row passes")
    _assert_equal([c["status"] for c in result["empty"]["checks"]], ["PASSED", "CHECKING"],
                  "an empty refresh keeps both columns")
    _assert_equal(result["empty"]["status"], "CHECKING", "a column still waiting keeps the row CHECKING")


def test_default_config_save_file_native() -> None:
    """Default Config exports in the desktop app go through the server (native Save dialog):
    Qt WebEngine on Windows ignores the page's <a download> links."""
    import tempfile
    page_source = Path(lc.__file__).read_text(encoding="utf-8")
    save_js = page_source[page_source.index("async function configCheckSave("):]
    save_js = save_js[:save_js.index("const blob = new Blob(")]
    _assert("if (packageNativeFileDialog)" in save_js and "/api/config-check/save-file" in save_js,
            "the desktop app saves Default Config exports through the server")
    saved_dir, saved_webview = lc._default_export_dir, lc.webview
    with tempfile.TemporaryDirectory() as tmp:
        try:
            lc._default_export_dir = lambda fallback: tmp
            lc.webview = None
            client = lc.app.test_client()
            csv_text = "\ufeff\"#\",\"Config\"\n\"1\",\"Ads\""
            data = client.post("/api/config-check/save-file", json={"filename": "default_config_android.csv", "content": csv_text}).get_json()
            _assert(data["ok"] and Path(data["path"]).read_text(encoding="utf-8") == csv_text, f"CSV saved as sent: {data}")
            data = client.post("/api/config-check/save-file", json={"filename": "../../VarConfig.json", "content": "{}"}).get_json()
            _assert(data["ok"] and Path(data["path"]).parent == Path(tmp) and Path(data["path"]).name == "VarConfig.json",
                    f"the file name cannot leave the export folder: {data}")
            bad = client.post("/api/config-check/save-file", json={"filename": "x.exe", "content": "a"})
            _assert(bad.status_code == 400, "only .csv / .json exports are written")
        finally:
            lc._default_export_dir, lc.webview = saved_dir, saved_webview


def test_default_config_check() -> None:
    """Default Config tab (main tool): RemoteConfig defaults in the game log vs the sheet export (id, android, ios)."""
    module = lc
    head = "12-10 10:38:46.001 20298 20411 I Unity   : [[Firebase,RemoteConfig]] "
    other = "12-10 10:38:46.001 20298 20500 I Unity   : [[Firebase,RemoteConfig]] "
    start = head + 'MobileFirebaseRemoteConfigService->_LogConfigs: {"label":"allConfigs","key":"%s","%s":"%s"}'
    log = "\n".join([
        start % ("AdBreakConfig", "value", ""),
        start % ("AdBreakConfig", "defaultValue", '{\\"enabled\\":true,\\"time_display\\":2}'),
        # Split over 3 lines (same TID), another thread's line in between; a space lost at a cut.
        (head + 'MobileFirebaseRemoteConfigService->_LogConfigs: {"label":"allConfigs","key":"RaceConfig",'
         '"defaultValue":"{\\"names\\":[\\"Dark'),
        other + "noise from another thread",
        head + 'inferno\\",\\"Sam\\"],\\"sp',
        head + 'eed\\":120}"}',
        start % ("MediationConfig", "defaultValue", '{\\"ad_unit_id\\":\\"and111\\"}'),
        start % ("SecretConfig", "defaultValue", '{\\"api_key\\":\\"LOGSECRET\\",\\"on\\":true}'),
        start % ("MarkXConfig", "defaultValue", '{\\"rewards\\":[1,2]}'),
        start % ("VarConfig", "defaultValue", "{}"),
    ])
    cfg = module.parse_config_check_log(log)
    _assert_equal(sorted(cfg), ["AdBreakConfig", "MarkXConfig", "MediationConfig", "RaceConfig", "SecretConfig", "VarConfig"],
                  "every _LogConfigs key is read")
    _assert_equal(cfg["RaceConfig"]["defaultValue"], '{"names":["Darkinferno","Sam"],"speed":120}',
                  "a value split over lines is joined (same TID only)")
    _assert(cfg["RaceConfig"]["split"] and not cfg["AdBreakConfig"]["split"], "split values are flagged")

    sheet = "\n".join([
        "id,android,ios",
        'AdBreakConfig,"{""enabled"":true, ""time_display"":2}",',
        'RaceConfig,"{""names"":[""Dark inferno"",""Sam""],""speed"":120}",',
        'MediationConfig,"{""ad_unit_id"":""and111""}","{""ad_unit_id"":""ios222""}"',
        'SecretConfig,"{""api_key"":""SHEETSECRET"",""on"":false}",',
        'MarkXConfig,"rewards"":[1,2]}",',
        'BannerConfig,"{""enabled"":true}",',
    ])
    android = module.parse_config_check_sheet(sheet, "android")
    ios = module.parse_config_check_sheet(sheet, "ios")
    _assert_equal((android["column"], ios["column"]), ("android", "ios"), "the platform picks the sheet column")
    _assert_equal(ios["values"]["MediationConfig"], '{"ad_unit_id":"ios222"}', "iOS reads its own column")
    _assert_equal(sorted(ios["fallback"]), ["AdBreakConfig", "BannerConfig", "MarkXConfig", "RaceConfig", "SecretConfig"],
                  "an empty iOS cell uses the Android value")
    two_columns = module.parse_config_check_sheet("AdBreakConfig\t{\"enabled\":true,\"time_display\":2}", "ios")
    _assert_equal(two_columns["values"], {"AdBreakConfig": '{"enabled":true,"time_display":2}'}, "a pasted 2-column TSV works")

    status = lambda results: {row["key"]: row["status"] for row in results}
    android_rows = module.compare_config_check(cfg, android["values"], android["fallback"])
    _assert_equal(status(android_rows), {
        "AdBreakConfig": "MATCH", "RaceConfig": "MATCH_SPLIT_ARTIFACT", "MediationConfig": "MATCH",
        "SecretConfig": "DIFF", "MarkXConfig": "SHEET_JSON_INVALID", "BannerConfig": "MISSING_IN_BUILD",
        "VarConfig": "EXTRA_IN_BUILD"}, "Android statuses")
    page_source = Path(module.__file__).read_text(encoding="utf-8")
    _assert(re.search(r"#configCheckResults \*\s*\{\s*user-select: text;", page_source),
            "Default Config results allow drag-select (pywebview turns selection off for the page)")
    result_export = '\ufeff"#","Config","Status","Details","Notes"\n"1","v600AudioAdsConfig","DIFF","x",""\n"2","VarConfig","MATCH","",""'
    picked = module.parse_config_check_sheet(result_export, "android")
    _assert(not picked["values"] and "Export của Default Config" in picked.get("error", ""),
            f"the tab's own result export is refused as a sheet: {picked}")
    numbered = module.parse_config_check_sheet("1\t{}\n2\t[]", "android")
    _assert(not numbered["values"] and "số thứ tự" in numbered.get("error", ""), f"row numbers are not config names: {numbered}")
    extra = next(row for row in android_rows if row["key"] == "VarConfig")
    _assert(extra["detail"] and extra["detail"][0].startswith("Giá trị trong build"), f"EXTRA_IN_BUILD shows the build value: {extra}")
    empty_extra = module._config_check_extra_row("EmptyConfig", {"value": "", "defaultValue": "", "split": False})
    _assert_equal(empty_extra["detail"], ['Giá trị trong build = ""'], "an empty build value is shown as \"\"")
    long_extra = module._config_check_extra_row("BigConfig", {"value": "", "split": False,
        "defaultValue": json.dumps({"levels": list(range(80)), "api_key": "abc"})})
    _assert(len(long_extra["detail"]) == 2 and '"levels"' in long_extra["detail"][1]
            and "abc" not in "".join(long_extra["detail"]) and long_extra.get("log_json"),
            f"a long build value is folded, masked and downloadable: {long_extra}")
    # The ->Get print of the same config, cut elsewhere, keeps the space: MATCH.
    get_head = "12-10 10:38:47.550 20298 20411 I Unity   : [RemoteConfig] RaceConfigRepository->Get: "
    with_get = module.parse_config_check_log(log + "\n" + "\n".join([
        get_head + '{"Name":"RaceConfig","_currentValueString":"{\\"names\\":[\\"Dark inferno\\",\\"S',
        get_head + 'am\\"],\\"speed\\":120}"}',
    ]))
    _assert_equal(with_get["RaceConfig"]["current"], '{"names":["Dark inferno","Sam"],"speed":120}',
                  "the ->Get print is joined over its lines")
    race = next(row for row in module.compare_config_check(with_get, android["values"]) if row["key"] == "RaceConfig")
    _assert_equal((race["status"], race["confirmed_by_get"], race["detail"]), ("MATCH", [".names[0]"], []),
                  "a space lost at a cut but present in the ->Get print is a MATCH")
    remote_set = {key: dict(value) for key, value in with_get.items()}
    remote_set["RaceConfig"]["value"] = '{"names":[]}'
    race_remote = next(row for row in module.compare_config_check(remote_set, android["values"]) if row["key"] == "RaceConfig")
    _assert_equal(race_remote["status"], "MATCH_SPLIT_ARTIFACT", "with a remote value the ->Get print is not the default")
    # Sheet mistakes seen in real sheets: said in Vietnamese, with the result after the fix.
    sheet_errors = module.compare_config_check(
        {"Session": {"value": "", "defaultValue": '{"session_timeout":300}', "split": False},
         "Parent": {"value": "", "defaultValue": '{"Unlocked":false}', "split": False},
         "Rating": {"value": "", "defaultValue": '{"show_popup":1}', "split": False},
         "Broken": {"value": "", "defaultValue": '{"a":1}', "split": False}},
        {"Session": '{\\"session_timeout\\":300}', "Parent": '{\n  "Unlocked": false\n}\u200b',
         "Rating": "", "Broken": '{"a": 1,}'})
    by_key = {row["key"]: row for row in sheet_errors}
    _assert(by_key["Session"]["status"] == "MATCH" and by_key["Session"]["sheet_escaped"]
            and not by_key["Session"]["detail"], f"a value copied from the log with \\\" escapes is a MATCH: {by_key['Session']}")
    escaped_diff = module.compare_config_check(
        {"Session": {"value": "", "defaultValue": '{"session_timeout":300}', "split": False}},
        {"Session": '{\\"session_timeout\\":600}'})[0]
    _assert(escaped_diff["status"] == "DIFF" and escaped_diff["sheet_escaped"]
            and "build (log) sai giá trị" in escaped_diff["detail"][0], f"an escaped value is still compared: {escaped_diff}")
    # The sheet is always right: messages say what the build is missing / has extra / gets wrong.
    wording = module.compare_config_check(
        {"Ads": {"value": "", "defaultValue": '{"units":[{"auto_reload":false},{"a":1}],"routes":[{"bid_floor":{"fixed":1.5}}],"n":2,"t":1}', "split": False}},
        {"Ads": '{"units":[{"auto_reload":false},{"a":1,"auto_retry":false}],"routes":[{}],"n":3,"t":"x","list":[1,2]}'})[0]["detail"]
    _assert(any(".units[1].auto_retry: build (log) thiếu, sheet = false" == d for d in wording), f"sheet-only key = build missing: {wording}")
    _assert(any(d.startswith(".routes[0].bid_floor: build (log) dư = ") and d.endswith(", sheet không có") for d in wording), f"log-only key = build extra: {wording}")
    _assert(any(d.startswith(".n: build (log) sai giá trị, build = 2 | sheet = 3") for d in wording), f"value diff = build wrong: {wording}")
    _assert(all("sheet thiếu" not in d and "chỉ có trong" not in d for d in wording), f"the sheet is never missing/extra: {wording}")
    _assert(by_key["Parent"]["status"] == "MATCH" and by_key["Parent"]["sheet_invisible"] == ["zero-width space U+200B"]
            and not by_key["Parent"]["detail"], f"an invisible character is ignored: {by_key['Parent']}")
    invisible_diff = module.compare_config_check(
        {"Parent": {"value": "", "defaultValue": '{"Unlocked":false,"name":"Dark inferno"}', "split": False}},
        {"Parent": '{"Unlocked":true,"name":"Dark\u00a0inferno"}\u200b'})[0]
    _assert(invisible_diff["status"] == "DIFF" and len(invisible_diff["detail"]) == 1
            and invisible_diff["detail"][0].startswith(".Unlocked"), f"invisible ignored, real difference kept: {invisible_diff}")
    _assert(by_key["Rating"]["status"] == "DIFF" and by_key["Rating"]["detail"][0].startswith("Ô sheet trống"),
            f"empty sheet cell: {by_key['Rating']}")
    _assert(by_key["Broken"]["status"] == "SHEET_JSON_INVALID" and not by_key["Broken"].get("fixed_matches")
            and "sau dấu phẩy phải là một tên key" in by_key["Broken"]["detail"][0]
            and 'Lỗi ở dòng 1 của ô, chỗ dấu ▶: «{"a": 1, ▶}»' in by_key["Broken"]["detail"][0],
            f"other JSON error, with the line and a marker: {by_key['Broken']}")
    junk = module.compare_config_check({"Season": {"value": "", "defaultValue": '{"enabled":true}', "split": False}},
                                       {"Season": "`"})[0]
    _assert(junk["status"] == "SHEET_JSON_INVALID" and junk["detail"][0] == "Ô sheet chỉ có «`», không phải JSON (có thể gõ nhầm).",
            f"a stray character in the cell is named: {junk}")
    # iOS syslog: \134 is a backslash, non-ASCII bytes are \M-x, a long line is cut with <…>.
    ios_head = "Dec 10 16:50:56 iPad HorseRacing(UnityFramework)[1607] <Notice>: [[Firebase,RemoteConfig]] "
    ios_start = ios_head + 'MobileFirebaseRemoteConfigService->_LogConfigs: {"label":"allConfigs","key":"%s","defaultValue":"%s'
    ios_log = "\n".join([
        ios_start % ("Speed", '{\\134"enabled\\134":false,\\134"name\\134":\\134"Caf\\M-C\\M-)\\134"}"}'),
        ios_start % ("Long", '{\\134"list\\134":[1,2,3,4<\\M-b\\M^@\\M-&>'),
        ios_start % ("LongDiff", '{\\134"list\\134":[1,9<\\M-b\\M^@\\M-&>'),
        ios_head + 'MobileFirebaseRemoteConfigService->_FetchComplete: {"isFaulted":true}',
    ])
    ios_cfg = module.parse_config_check_log(ios_log)
    _assert_equal(ios_cfg["Speed"]["defaultValue"], '{"enabled":false,"name":"Café"}', "iOS vis escapes are decoded")
    _assert(ios_cfg["Long"].get("truncated") and ios_cfg["Long"]["defaultValue"] == '{"list":[1,2,3,4',
            f"a line cut by iOS is kept as cut, not joined with the next lines: {ios_cfg['Long']}")
    ios_sheet = {"Speed": '{"enabled": false, "name": "Café"}', "Long": '{\n  "list": [1, 2, 3, 4, 5, 6]\n}',
                 "LongDiff": '{"list": [1, 2, 3]}'}
    ios_result = {row["key"]: row for row in module.compare_config_check(ios_cfg, ios_sheet)}
    _assert_equal(ios_result["Speed"]["status"], "MATCH", "a decoded iOS value matches")
    _assert(ios_result["Long"]["status"] == "PARTIAL_MATCH" and "Log iOS bị cắt" in ios_result["Long"]["detail"][0],
            f"a cut iOS value matching the sheet start is PARTIAL_MATCH: {ios_result['Long']}")
    _assert(ios_result["LongDiff"]["status"] == "DIFF" and "khác sheet ngay từ ký tự thứ" in ios_result["LongDiff"]["detail"][0],
            f"a cut iOS value that already differs is DIFF: {ios_result['LongDiff']}")
    # The repository's ->Get print of the same config is split over lines, not cut: use it.
    get_ios = ios_head.replace("[[Firebase,RemoteConfig]] ", "[RemoteConfig] ") + "LongRepository->Get: "
    ios_cfg_get = module.parse_config_check_log(ios_log + "\n" + "\n".join([
        get_ios + '{"Name":"Long","_currentValueString":"{\\134"list\\134":[1,2,3,',
        get_ios + '4,5,6]}"}',
    ]))
    _assert_equal(ios_cfg_get["Long"]["current"], '{"list":[1,2,3,4,5,6]}', "the iOS ->Get print is joined over its lines")
    long_get = next(row for row in module.compare_config_check(ios_cfg_get, ios_sheet) if row["key"] == "Long")
    _assert((long_get["status"], long_get.get("from_get")) == ("MATCH", True),
            f"a cut _LogConfigs value is checked in full with the ->Get print: {long_get}")
    # iOS can cut the line without the <…> mark, and lose the space where it cuts ->Get.
    get_tips = get_ios.replace("LongRepository", "TipsRepository")
    bare_log = "\n".join([
        ios_start % ("Tips", '{\\134"a\\134":\\134"Mark X - sw'),
        ios_head + 'MobileFirebaseRemoteConfigService->_FetchComplete: {"isFaulted":true}',
        get_tips + '{"Name":"Tips","_currentValueString":"{\\134"a\\134":\\134"Mark X',
        get_tips + '- switch\\134",\\134"b\\134":\\134"Skipits\\134",\\134"c\\134":\\134"one two\\134"}"}',
    ])
    bare_cfg = module.parse_config_check_log(bare_log)
    _assert(bare_cfg["Tips"].get("truncated") and bare_cfg["Tips"]["defaultValue"] == '{"a":"Mark X - sw',
            f"a value without its end is cut, and the next print is not joined to it: {bare_cfg['Tips']}")

    def bare_row(sheet_text):
        return module.compare_config_check(bare_cfg, {"Tips": sheet_text})[0]
    bare = bare_row('{"a": "Mark X - switch", "b": "Skip\'its", "c": "one two"}')
    _assert((bare["status"], bare.get("space_lost_at_cut"), len(bare["detail"])) == ("DIFF", [".a"], 1)
            and bare["detail"][0].startswith(".b:"),
            f"only the real difference is listed, not the space lost at the cut: {bare}")
    real_space = bare_row('{"a": "Mark X - switch", "b": "Skip\'its", "c": "onetwo"}')
    _assert_equal(len(real_space["detail"]), 2, "a space that differs away from the cut is still reported")
    _assert_equal(bare_row('{"a": "Mark X - switch", "b": "Skipits", "c": "one two"}')["status"], "MATCH_SPLIT_ARTIFACT",
                  "only a space lost at the cut: not a DIFF")
    # The build value is shown as the phone logged it, never decoded.
    as_logged = module.compare_config_check(ios_cfg, dict(ios_sheet, Speed='{"enabled": false, "name": "Cafe"}'))
    speed = next(row for row in as_logged if row["key"] == "Speed")
    _assert("Caf\\M-C\\M-)" in speed["detail"][0] and "é" not in speed["detail"][0],
            f"the build value must be the log's own text: {speed['detail']}")
    # null and "" are shown as they are in the log, never swapped or left blank.
    null_line = ios_head + 'MobileFirebaseRemoteConfigService->_LogConfigs: {"label":"allConfigs","key":"%s","defaultValue":%s}'
    null_cfg = module.parse_config_check_log("\n".join([
        null_line % ("NullConfig", "null"), null_line % ("BlankConfig", '""'), null_line % ("NullField", '"{\\134"a\\134":null,\\134"b\\134":\\134"\\134"}"')]))
    shown = {row["key"]: (row["status"], row["detail"]) for row in module.compare_config_check(null_cfg, {})}
    _assert_equal(shown["NullConfig"][1], ["Giá trị trong build = null"], "a null build value is shown as null")
    _assert_equal(shown["BlankConfig"][1], ['Giá trị trong build = ""'], "an empty build value is shown as empty text")
    _assert_equal(shown["NullField"][1], ['Giá trị trong build = {"a": null, "b": ""}'], "null and empty fields are kept")
    wanted = {"NullConfig": "text", "BlankConfig": "text", "NullField": '{"a": "x", "b": null}'}
    shown = {row["key"]: (row["status"], row["detail"]) for row in module.compare_config_check(null_cfg, wanted)}
    _assert(shown["NullConfig"][0] == "DIFF" and "build = null |" in shown["NullConfig"][1][0], f"null DIFF: {shown['NullConfig']}")
    _assert(shown["BlankConfig"][0] == "DIFF" and 'build = "" |' in shown["BlankConfig"][1][0], f"empty DIFF: {shown['BlankConfig']}")
    _assert('build = null | sheet = "x"' in shown["NullField"][1][0] and 'build = "" | sheet = null' in shown["NullField"][1][1],
            f"a null or empty field is shown with its value: {shown['NullField']}")
    # A build value shaped like another config (same first key) while the sheet differs: say so.
    mixed = module.compare_config_check(
        {"LevelConfig": {"value": "", "defaultValue": '{"layouts":{"tutorial":{"slot_1":["1","2"],"deck":["3"]}}}', "split": False},
         "LayoutConfig": {"value": "", "defaultValue": '{"layouts":{"tutorial":{"slot_1":["2","1"],"deck":["3"]}}}', "split": False}},
        {"LevelConfig": '[{"id": 0, "board": 4}]', "LayoutConfig": '{"layouts":{"tutorial":{"slot_1":["2","1"],"deck":["3"]}}}'})
    level = next(row for row in mixed if row["key"] == "LevelConfig")
    _assert(level["status"] == "DIFF" and level["detail"][0].startswith("Default của LevelConfig trong build có dạng giống LayoutConfig"),
            f"a value shaped like another config gets a hint: {level}")
    ios_rows = module.compare_config_check(cfg, ios["values"], ios["fallback"])
    _assert_equal(status(ios_rows)["MediationConfig"], "DIFF", "the iOS column is compared on iOS")
    secret = next(row for row in android_rows if row["key"] == "SecretConfig")
    text = json.dumps(android_rows)
    _assert("SHEETSECRET" not in text and "LOGSECRET" not in text.replace(json.dumps(secret.get("log_json")), ""),
            "api keys are masked in the details")
    _assert(any(".on" in line for line in secret["detail"]), "the real difference is listed")

    client = module.app.test_client()
    response = client.post("/api/config-check", data={
        "platform": "ios",
        "log_file": (io.BytesIO(log.encode("utf-8")), "game_full.log"),
        "sheet_file": (io.BytesIO(sheet.encode("utf-8")), "sheet.csv"),
    }, content_type="multipart/form-data")
    raw = response.get_data(as_text=True)
    data = response.get_json()
    _assert(data["success"] and data["platform"] == "ios" and data["sheet_column"] == "ios", f"route works: {data}")
    _assert("SHEETSECRET" not in raw and "LOGSECRET" not in raw, "the results never carry api keys")
    rows = {row["key"]: row for row in data["results"]}
    _assert(rows["MarkXConfig"]["has_log_json"] and "log_json" not in rows["MarkXConfig"],
            "the build JSON is offered, not sent with the results")
    download = client.post("/api/config-check/log-json", data={"token": data["token"], "key": "MarkXConfig"}).get_json()
    _assert_equal(download, {"success": True, "json": '{"rewards":[1,2]}'}, "Download gives the build's minified JSON")
    _assert(not client.post("/api/config-check/log-json", data={"token": "x", "key": "MarkXConfig"}).get_json()["success"],
            "an unknown result gives no JSON")
    empty = client.post("/api/config-check", data={"log_file": (io.BytesIO(b"nothing"), "a.log"), "sheet_text": sheet},
                        content_type="multipart/form-data").get_json()
    _assert(not empty["success"] and "RemoteConfig" in empty["error"], "a log without configs is reported")
    def post_files(log_name, sheet_name, extra=None):
        payload = {"log_file": (io.BytesIO(log.encode("utf-8")), log_name),
                   "sheet_file": (io.BytesIO(sheet.encode("utf-8")), sheet_name)}
        payload.update(extra or {})
        return client.post("/api/config-check", data=payload, content_type="multipart/form-data").get_json()
    wrong_log = post_files("game_full.txt", "sheet.csv")
    _assert(not wrong_log["success"] and ".log" in wrong_log["error"], f"the game log must be a .log: {wrong_log}")
    for bad_sheet in ("sheet.tsv", "sheet.txt", "sheet.xlsx"):
        wrong_sheet = post_files("game_full.log", bad_sheet)
        _assert(not wrong_sheet["success"] and ".csv" in wrong_sheet["error"], f"the sheet must be a .csv: {bad_sheet}")
    two_logs = client.post("/api/config-check", data={
        "log_file": [(io.BytesIO(log.encode("utf-8")), "a.log"), (io.BytesIO(log.encode("utf-8")), "b.log")],
        "sheet_text": sheet}, content_type="multipart/form-data").get_json()
    _assert(not two_logs["success"] and "1 file" in two_logs["error"], f"only one game log is taken: {two_logs}")
    _assert(post_files("GAME_FULL.LOG", "Sheet.CSV")["success"], "the extension check ignores case")

    html = lc.HTML_TEMPLATE
    for needle in ('onclick="switchTab(\'DefaultConfig\')">Default Config</button>', 'id="tabContentDefaultConfig"',
                   "'tabContentDefaultConfig'", "if (tabName === 'DefaultConfig') configCheckOnTabShown();",
                   "return activePlatform === 'ios' ? 'ios' : 'android';",
                   "fetch('/api/config-check', { method: 'POST', body: formData })",
                   'id="configCheckExportBtn"', "data-config-download",
                   "refreshConfigCheckForPlatform();", "'PARTIAL_MATCH': 'text-teal-500'", "if (platformChanged) refreshConfigCheckForPlatform();",
                   "if (canRerun && form) form.requestSubmit();",
                   'id="configCheckLogFile" accept=".log" data-config-check-ext=".log"',
                   'id="configCheckSheetFile" accept=".csv" data-config-check-ext=".csv"',
                   "function configCheckFileTypeError(input)"):
        _assert(needle in html, f"Default Config UI is missing {needle}")
    service_html = (ROOT / "services_checker" / "app.py").read_text(encoding="utf-8")
    _assert("config-check" not in service_html, "Default Config lives in the main tool, not in Services Checker")


def test_dependencies_check_ios_report_and_log() -> None:
    """iOS Dependencies check like Android: ios_dependencies.txt (pods and Swift packages) +
    the game log, with its own presets/mapping. A Podfile is no longer read."""
    service_path = ROOT / "services_checker" / "app.py"
    spec = importlib.util.spec_from_file_location("eventinspector_services_dependencies_ios", service_path)
    module = importlib.util.module_from_spec(spec)
    sys.modules["eventinspector_services_dependencies_ios"] = module
    try:
        spec.loader.exec_module(module)
        ios_report = "\n".join([
            "iOS dependencies",
            "App: com.example.game 4.1.0 (1)",
            "",
            "===== Embedded frameworks (archive Info.plist) =====",
            "Framework     Version  Build",
            "----------------------------",
            "zMaticoo      1.0      1",
            "Total: 1",
            "",
            "===== CocoaPods (Podfile.lock) =====",
            "Pod                              Version",
            "----------------------------------------",
            "BidMachine                       3.8.2",
            "OdeeoSDK                         3.10.0",
            "TaurusxAdsSDK                    1.19.0",
            "TaurusxAdsSDK/IronSourceAdapter  1.19.0",
            "zMaticoo                         2.3.0",
            "Total: 5",
            "",
            "===== Swift packages (Package.resolved) =====",
            "Package                                    Version          URL",
            "---------------------------------------------------------------",
            "adsglobalpackage                           8.5.0-release.6  https://github.com/bytedance/AdsGlobalPackage",
            "applovin-max-swift-package-bidmachine      308020000.0.0    https://github.com/AppLovin/x.git",
            "applovin-max-swift-package-verve           3100100.0.0      https://github.com/AppLovin/y.git",
            "bidmachine-spm                             3.8.2            https://github.com/bidmachine/BidMachine-SPM.git",
            "levelplay-voodoo-adapter-swift-package     5.4.0            https://github.com/ironsource-mobile/z",
            "levelplay-pangle-adapter-swift-package     5.45.0           https://github.com/ironsource-mobile/p",
            "Total: 6",
            "",
            "===== Unity packages (Packages/manifest.json) =====",
            "Package               Version",
            "-----------------------------",
            "com.unity.purchasing  5.6.2",
            "Total: 1",
        ])
        report = module.parse_ios_dependencies_report(ios_report)
        found = report["found"]
        _assert_equal(len(found), 11, f"only pods and Swift packages are read: {sorted(found)}")
        _assert_equal(report["project"], "com.example.game 4.1.0 (1)", "the App line names the build")
        _assert_equal(found["pod:TaurusxAdsSDK/IronSourceAdapter"], ["1.19.0"], "subspecs keep their name")
        _assert_equal(found["pod:zMaticoo"], ["2.3.0"], "the placeholder framework version is not used")
        _assert_equal((found["spm:applovin-max-swift-package-bidmachine"], found["spm:applovin-max-swift-package-verve"]),
                      (["3.8.2.0.0"], ["3.10.1.0"]), "packed AppLovin MAX versions are unpacked")
        _assert_equal(found["spm:adsglobalpackage"], ["8.5.0.6"], "Pangle release suffix is a version part")
        _assert_equal(module.parse_ios_dependencies_report("target 'x' do\n  pod 'OdeeoSDK', '3.10.0'\nend")["found"], {},
                      "a Podfile is not an iOS dependencies report")
        swift_rows = {row["name"]: row["status"] for row in module.compare_dependencies_report(
            report,
            "1\tPangle\t5.45.0.0\t8.5.0.6\n2\tBidMachine\t\t3.8.2\n3\tBidMachine - MAX\t3.8.2.0.1\n4\tmyTarget\tRemoved\n5\tVerve - MAX\tRemoved",
            {"Pangle": {"adapter": "pod:IronSourcePangleAdapter|spm:levelplay-pangle-adapter-swift-package", "native": "spm:adsglobalpackage"},
             "BidMachine": {"native": "pod:BidMachine|spm:bidmachine-spm"},
             "BidMachine - MAX": {"adapter": "spm:applovin-max-swift-package-bidmachine"},
             "myTarget": {"adapter": "pod:IronSourceMyTargetAdapter"},
             "Verve - MAX": {"adapter": "spm:applovin-max-swift-package-verve"}})}
        _assert_equal(swift_rows, {"Pangle": "PASSED", "BidMachine": "PASSED", "BidMachine - MAX": "FAILED",
                                   "myTarget": "PASSED", "Verve - MAX": "FAILED"},
                      "5.45.0 = 5.45.0.0, pod + Swift package count once, a real difference and a kept Removed SDK fail")
        android = module.compare_dependencies_report({"found": {"a:b": ["5.45.0"]}, "modules": []}, "1\tX\t5.45.0.0",
                                                     {"X": {"adapter": "a:b"}})
        _assert_equal(android[0]["status"], "FAILED", "Android versions are still compared exactly")
        mapping = module._normalize_dependencies_lib_mapping({
            "TaurusX": {"adapter": "pod:TaurusxAdsSDK/IronSourceAdapter", "native": "pod:TaurusxAdsSDK"},
            "Odeeo": {"native": "pod:OdeeoSDK"},
            "Voodoo": {"adapter": "pod:IronSourceVoodooAdapter|spm:levelplay-voodoo-adapter-swift-package"},
            "Yeahmobi/ Maticoo": {"adapter": "pod:ISzMaticooAdapter", "native": "pod:zMaticoo"},
        })
        _assert_equal(mapping["TaurusX"]["adapter"], "pod:TaurusxAdsSDK/IronSourceAdapter", "pod: sources must be accepted")
        _assert("spm:" in mapping["Voodoo"]["adapter"], "spm: sources must be accepted")
        expected = "\n".join([
            "ID\tAds Network\tAdapter\tNative\tUnity_plugin\tAuto",
            "1\tVoodoo\t5.5.0.0\t3.17.2\t\tSDK Check",
            "2\tBigo Ads\t5.12.0.0\t6.1.0\t\tSDK Check",
            "3\tTaurusX\t1.19.0\t1.19.0\t\tChecker",
            "4\tYeahmobi/ Maticoo\t2.3.1\t2.3.1\t\tChecker",
            "5\tOdeeo\t\t3.10.0\t\tChecker",
            "6\tKidoz\tSkip\tSkip\t\tChecker",
            "7\tMobilefuse - MAX\t1.12.0.1\t\t\tChecker",
            "8\tBrightData\tRemoved\t\t\tBrightSDK",
            "9\tGoogle UMP Plugin\t11.5.0\t\t\tGitlab",
        ])
        sdk_text = module.dependencies_init_sdk_text(expected, mapping)
        _assert_equal(sdk_text.splitlines()[1:], ["Voodoo\t5.5.0.0\t3.17.2", "Bigo Ads\t5.12.0.0\t6.1.0"],
                      "only the SDK Check rows go to the game log check")
        init = {"networks": {
            "voodoo": {"adapter": {"expected": "5.5.0.0", "actual": "5.5.0.0", "status": "PASSED"},
                       "native": {"expected": "3.17.2", "actual": "3.17.2", "status": "PASSED"}},
            "bigoads": {"adapter": {"expected": "5.12.0.0", "actual": "5.12.0.0", "status": "PASSED"}},
        }}
        rows = {row["name"]: row for row in module.compare_dependencies_report(report, expected, mapping, None, init)}
        voodoo = rows["Voodoo"]
        _assert_equal((voodoo["checks"][0]["source"], voodoo["checks"][0]["actual"], voodoo["file_status"]),
                      ("Dependencies", "5.4.0", "FAILED"), "an SDK Check row is also checked in the dependencies file")
        _assert_equal((voodoo["init"]["status"], voodoo["status"]), ("PASSED", "FAILED"), "file FAILED + log PASSED is FAILED")
        _assert_equal((rows["Bigo Ads"]["checks"], rows["Bigo Ads"]["init"]["status"], rows["Bigo Ads"]["status"]),
                      ([], "PASSED", "PASSED"), "an SDK Check row without a mapping is read from the log only")
        _assert_equal(rows["TaurusX"]["status"], "PASSED", "Checker rows pass when the file has the version")
        _assert_equal({c["column"]: c["source"] for c in rows["TaurusX"]["checks"]}, {"Adapter": "Dependencies", "Native": "Dependencies"},
                      "same source name as Android")
        _assert_equal(rows["TaurusX"]["init"], None, "Checker rows have no Init status")
        maticoo = {c["column"]: (c["actual"], c["status"]) for c in rows["Yeahmobi/ Maticoo"]["checks"]}
        _assert_equal(maticoo, {"Adapter": ("Not found", "FAILED"), "Native": ("2.3.0", "FAILED")},
                      "a missing pod and a different version fail")
        _assert_equal((rows["Kidoz"]["status"], rows["Kidoz"]["skipped"]), ("NOT TEST", "Skip"), "Skip rows are NOT TEST")
        _assert_equal(rows["Mobilefuse - MAX"]["status"], "NO MAPPING", "a Checker row without a mapping is NO MAPPING")
        _assert("BrightData" in rows and "Google UMP Plugin" not in rows, "without the iOS rule only Gitlab is left out")
        ios_results = module.compare_dependencies_report(
            report, expected, mapping, None, init, checked_autos=module.IOS_CHECKED_AUTO, skip_unmapped=True)
        ios_rows = {row["name"] for row in ios_results}
        _assert(not ios_rows & {"BrightData", "Google UMP Plugin"},
                "iOS checks only SDK Check / Checker rows; others stay empty")
        _assert(not any(row["status"] == "NO MAPPING" for row in ios_results),
                "iOS checks only what the file can show: no NO MAPPING")
        _assert("Mobilefuse - MAX" not in ios_rows, "an iOS row with no mapping is not checked")
        without_ia = {row["name"]: row["status"] for row in module.compare_dependencies_report(report, expected, mapping, None, init, False)}
        _assert_equal(without_ia["Odeeo"], "NOT TEST", "the Inplay + Audio tickbox applies to iOS too")

        # Newer reports name the modules linked from a Swift package; declared pods are not proof.
        linked = module.parse_ios_dependencies_report("\n".join([
            "===== Swift packages (Package.resolved) =====", "ios_sdk   5.9.0   https://github.com/adjust/ios_sdk.git",
            "===== Linked Swift package products (project.pbxproj) =====",
            "Product   Version   Package   Targets", "AdjustGoogleOdmPlugin   5.9.0   ios_sdk   UnityFramework",
            "AppLovinMediationBidMachineAdapter   3.8.2.0.0 (raw 308020000.0.0)   AppLovin-MAX-Swift-Package-BidMachine   UnityFramework",
            "===== Declared iOS dependencies (Assets/**/*Dependencies.xml) =====",
            "Name   Kind   Version   Declared in   Notes", "OnlyDeclared   pod   1.2.3   Assets/X.xml",
            "===== Unity packages (Packages/manifest.json) =====", "com.example.pkg   1.0.0"]))
        _assert_equal(linked["found"], {"spm:ios_sdk": ["5.9.0"], "spm:AdjustGoogleOdmPlugin": ["5.9.0"],
                                        "spm:AppLovinMediationBidMachineAdapter": ["3.8.2.0.0"]}, "linked Swift package products")

        # "Removed": only the file shows it is gone; the game log is never waited for.
        gone = "2\tMAX\tRemoved\t1.19.0\t\tSDK Check\n16\tmyTarget\tRemoved\tRemoved\t\tSDK Check\n17\tKept\tRemoved\t\t\tSDK Check"
        gone_map = {"MAX": {"adapter": "pod:NotThere", "native": "pod:TaurusxAdsSDK"},
                    "myTarget": {"adapter": "pod:NotThere", "native": "pod:NotThere"}, "Kept": {"adapter": "pod:TaurusxAdsSDK"}}
        _assert_equal(module.dependencies_init_sdk_text(gone, gone_map), "", "Removed rows are not sent to the game log check")
        gone_rows = module.compare_dependencies_report(report, gone, gone_map, None, {"networks": {}},
                                                       checked_autos=module.IOS_CHECKED_AUTO, skip_unmapped=True)
        _assert_equal([(row["name"], row["init"], row["status"]) for row in gone_rows],
                      [("MAX", None, "PASSED"), ("myTarget", None, "PASSED"), ("Kept", None, "FAILED")],
                      "Removed rows have no Init status; one still in the file fails")

        client = module.app.test_client()
        original_fetch, original_mapping = module.fetch_dependencies_init, module._load_dependencies_lib_mapping
        calls = []
        module.fetch_dependencies_init = lambda text, *a, **k: (calls.append((text, k.get("clear"))) or {
            "networks": init["networks"], "devices": ["iPhone"], "connected": ["iPhone"], "active": True,
            "paused": False, "error": "", "platform": "android"})
        module._load_dependencies_lib_mapping = lambda platform="android": mapping if platform == "ios" else {}
        try:
            data = client.post("/analyze_dependencies", data={
                "platform": "ios", "expected_versions": expected, "use_sdk_log": "1", "include_inplay_audio": "1",
                "ios_dependencies_file": (io.BytesIO(ios_report.encode("utf-8")), "ios_dependencies.txt"),
            }, content_type="multipart/form-data").get_json()
            _assert(data["success"] and data["platform"] == "ios", f"iOS analysis must succeed: {data}")
            _assert_equal((data["filename"], data["library_count"], data["project"]),
                          ("ios_dependencies.txt", 11, "com.example.game 4.1.0 (1)"), "the file, its libraries and the build are shown")
            _assert_equal({row["name"]: row["status"] for row in data["results"]}["TaurusX"], "PASSED", "iOS route uses the iOS mapping")
            _assert_equal(calls[-1], (sdk_text, True), "a new iOS analysis restarts the log check with the SDK Check rows")
            _assert_equal(data["sdk_log"]["platform"], "android", "the main app platform is passed on for the warning")
            missing = client.post("/analyze_dependencies", data={"platform": "ios", "expected_versions": expected}).get_json()
            _assert(not missing["success"] and "iOS dependencies file" in missing["error"], "iOS needs the file or the log check")
            wrong = client.post("/analyze_dependencies", data={
                "platform": "ios", "expected_versions": expected,
                "ios_dependencies_file": (io.BytesIO(b"pod 'OdeeoSDK', '3.10.0'"), "Podfile"),
            }, content_type="multipart/form-data").get_json()
            _assert(not wrong["success"] and "ios_dependencies.txt" in wrong["error"], "a Podfile is refused with a clear message")
            live = client.post("/dependencies_log/results", data={"platform": "ios", "expected_versions": expected,
                                                                 "include_inplay_audio": "1"}).get_json()
            _assert_equal([row["name"] for row in live["rows"]], ["Voodoo", "Bigo Ads"], "live refresh uses the iOS rows")
            _assert("BrightData" not in {row["name"] for row in data["results"]}
                    and "BrightData" in {row["name"] for row in data["expected_rows"]},
                    "a BrightSDK row is not checked but keeps its line for Copy")
        finally:
            module.fetch_dependencies_init, module._load_dependencies_lib_mapping = original_fetch, original_mapping

        html = client.get("/").get_data(as_text=True)
        for needle in ('id="dependencies-platform"', 'id="dependencies-ios-check-preset"', 'name="ios_dependencies_file"',
                       "presetKey: 'dependencies_ios_presets', platform: 'ios'", "formData.set('platform', platform);",
                       "formData.append('platform', dependenciesResultPlatform);", "switch its Platform to"):
            _assert(needle in html, f"iOS Dependencies UI is missing {needle}")
        _assert_equal(module._load_dependencies_ios_check_presets is not None, True, "iOS preset loader exists")
        # The tab follows the Platform selected in EventInspector.
        for needle in ("fetch('/dependencies_log/platform'", "setInterval(syncDependenciesPlatform, 3000);",
                       'title="Follows the Platform selected in EventInspector"'):
            _assert(needle in html, f"platform sync is missing {needle}")
        main_client = lc.app.test_client()
        with lc.lock:
            saved_platform = lc.active_platform
            lc.active_platform = "ios"
        try:
            main_platform = main_client.get("/api/dependencies-log/platform").get_json()["platform"]
        finally:
            with lc.lock:
                lc.active_platform = saved_platform
        _assert_equal(main_platform, "ios", "EventInspector reports its selected platform")

        class FakePlatformResponse:
            def __init__(self, payload):
                self.payload = payload
            def raise_for_status(self):
                return None
            def json(self):
                return self.payload

        original_get = module.requests.get
        try:
            module.requests.get = lambda url, timeout=2: FakePlatformResponse({"platform": "ios"})
            _assert_equal(module.fetch_main_platform("http://main"), "ios", "iOS in EventInspector -> iOS here")
            module.requests.get = lambda url, timeout=2: FakePlatformResponse({"platform": "android"})
            _assert_equal(module.fetch_main_platform("http://main"), "android", "Android in EventInspector -> Android here")
        finally:
            module.requests.get = original_get
        saved_env = os.environ.pop("EVENTINSPECTOR_MAIN_URL", None)
        try:
            _assert_equal(client.get("/dependencies_log/platform").get_json(), {"platform": ""},
                          "outside EventInspector there is no platform to follow")
        finally:
            if saved_env is not None:
                os.environ["EVENTINSPECTOR_MAIN_URL"] = saved_env
    finally:
        sys.modules.pop("eventinspector_services_dependencies_ios", None)

    # The real iOS presets: own files, every value mapped to a pod or Swift package.
    presets = json.loads((ROOT / "services_checker" / "dependencies_ios_check_presets.json").read_text(encoding="utf-8"))
    ios_mapping = module._normalize_dependencies_lib_mapping(
        json.loads((ROOT / "services_checker" / "dependencies_ios_report_mapping.json").read_text(encoding="utf-8")))
    _assert(presets and ios_mapping, "iOS Dependencies presets and mapping must not be empty")
    _assert(all(part.startswith(("pod:", "spm:")) for entry in ios_mapping.values()
                for col, source in entry.items() if col != "init" for part in source.split("|")),
            "the iOS mapping reads pods and Swift packages only")
    for preset_name, preset in presets.items():
        _assert_equal(preset.get("platform"), "ios", f"{preset_name} iOS Dependencies preset must be iOS")
        rows = module._dependency_expected_rows("\n".join(preset.get("lines") or []))
        _assert(rows and all(row_id.isdigit() for row_id, *_ in rows), f"{preset_name}: rows need an ID")
        _assert({"SDK Check", "Checker"} <= {auto for *_, auto in rows}, f"{preset_name}: sheet Auto column copied")
        for _row_id, name, values, auto in rows:
            # Not in the file: in-play / audio SDKs shipped as Unity plugins (game log only).
            if auto not in {"SDK Check", "Checker"} or name in {"Adverty", "Gadsme", "AudioMob"}:
                continue
            for (column, _label), value in zip(module.DEPENDENCY_COLUMNS, values):
                if value and value.casefold() != "skip":
                    _assert(column in ios_mapping.get(name, {}), f"{preset_name}: nothing mapped for {name} {column}")


TESTS: List[Callable[[], None]] = [
    test_manifest_contract,
    test_manifest_payload_integrity,
    test_canonical_update_channel_contract,
    test_package_code_mapping,
    test_package_log_presets_contract,
    test_installation_id_state_machine,
    test_installation_id_log_parsing,
    test_sdk_exact_contracts,
    test_sdk_check_crashlytics_only_game_package,
    test_sdk_check_integration_versions_stay_with_their_network,
    test_sdk_check_ios_firebase_only_game_process,
    test_cloudx_sdk_adapter_metadata,
    test_max_sdk_logs,
    test_ios_max_sdk_search_only,
    test_audiomob_open_measurement_sdk_log,
    test_sdk_preset_switch_does_not_race_stop_start,
    test_clear_all_resets_sdk_check_state,
    test_platform_reconnect_contract,
    test_platform_bootstrap_sdk_state_contract,
    test_device_filter_reset_contract,
    test_platform_switch_drops_stale_device_status_contract,
    test_ios_reader_singleton_contract,
    test_ios_transport_fallback_contract,
    test_device_names_popup,
    test_shared_device_names,
    test_popup_keyboard,
    test_usb_only_device_readers,
    test_ios_full_log_launch,
    test_ios_os_trace_reader,
    test_clear_app_data,
    test_ios_discovery_grace_contract,
    test_ios_reader_liveness_contract,
    test_android_logcat_reconnect_cursor_contract,
    test_package_consumer_replacement_guard,
    test_clear_does_not_reopen_replay_dedup_contract,
    test_ios_package_frame_buffer_has_memory_guard,
    test_android_tracking_stream_reassembles_wrapped_records,
    test_ios_tracking_stream_reassembles_repeated_header_wrap,
    test_package_log_delta_sends_only_new_rows,
    test_package_log_reset_and_sync_protocol,
    test_package_log_raw_and_db_seq_contract,
    test_package_log_db_drop_diagnostics,
    test_macos_restart_relaunches_through_launchservices,
    test_package_log_db_writer_survives_write_errors,
    test_package_log_older_rows_and_db_status,
    test_package_log_stuck_sessions_and_row_counts,
    test_package_log_sessions_api_pages,
    test_package_log_retention_policy,
    test_package_log_compact_api,
    test_specific_validator_delta_matches_full_rebuild,
    test_specific_validator_filters_clear_and_snapshot,
    test_specific_validator_delta_ui_contract,
    test_validator_delta_matches_server_table,
    test_validator_delta_ui_contract,
    test_revenue_delta_matches_full_rebuild,
    test_live_tables_delta_snapshot_and_clear,
    test_live_tables_ui_contract,
    test_ui_zoom_setting_contract,
    test_specific_filter_boxes_compact,
    test_full_window_layout,
    test_indiez_logo_footer,
    test_performance_monitor_parsers,
    test_performance_low_fps_capture,
    test_performance_android_prebuffer,
    test_performance_clear_captures,
    test_performance_recorded_sessions,
    test_package_history_multi_select,
    test_log_detail_joins_split_json,
    test_performance_help_tooltips,
    test_performance_ios_monitor,
    test_performance_ios_tool_detection,
    test_performance_restart_on_game_switch,
    test_clipboard_fallback_for_windows_app,
    test_sdk_check_results_text_size,
    test_repository_moved_to_indiezvn,
    test_package_log_delta_ui_contract,
    test_package_log_clear_view_is_ui_only,
    test_main_script_has_unique_top_level_names,
    test_android_package_log_ignores_global_pause,
    test_ios_package_log_preserves_multiline_records,
    test_ios_package_log_tidevice_nul_framing,
    test_ios_package_log_tidevice_newline_stream_does_not_merge_kernel,
    test_ios_max_load_ads_from_package_frame_contract,
    test_sdk_base_name_matching,
    test_sdk_check_preset_contract,
    test_rendered_sdk_preset_javascript_contract,
    test_default_ad_event_contract,
    test_default_ad_event_leader_is_banner,
    test_ios_default_ad_event_tracking_record,
    test_exact_duplicate_record_dedup_across_ios_tabs,
    test_installation_id_copy_contract,
    test_sdk_failed_groups_sort_first,
    test_release_build_marker,
    test_bright_skad_ipa_inspection_contract,
    test_preset_revert_protection_contract,
    test_rewarded_bidding_filter_contract,
    test_package_quick_filters_api,
    test_package_history_split_by_platform,
    test_package_log_switch_project_keeps_session,
    test_package_quick_filter_history_query,
    test_package_quick_filter_upgrade_backup_export_import,
    test_price_rotation_exact_parser,
    test_package_log_row_copy_contract,
    test_load_ads_provider_contract,
    test_load_ads_max_contract,
    test_load_ads_levelplay_displayed,
    test_load_ads_open_sheet_button,
    test_ios_load_ads_max_viewability_contract,
    test_ios_load_ads_max_viewability_record_boundary_contract,
    test_ios_load_ads_max_delegate_contract,
    test_levelplay_impression_data_callback_contract,
    test_max_callback_contract,
    test_release_payload_sync,
    test_macos_architecture_contract,
    test_update_candidate_does_not_downgrade,
    test_services_checker_gradle_mapping_contract,
    test_services_checker_google_billing_from_manifest,
    test_services_checker_live_preset_refresh_after_restart,
    test_services_checker_git_value_reload_from_real_commit,
    test_sdk_preset_git_value_reload_from_real_commit,
    test_canonical_manifest_build_contract,
    test_update_flow_canonical_v25,
    test_windows_portable_update_staging,
    test_build_scripts_clean_outputs,
    test_windows_release_build_version_contract,
    test_windows_update_http_smoke,
    test_windows_update_recovery_script,
    test_services_checker_bridge_contract,
    test_services_checker_resource_contract_is_platform_neutral,
    test_native_download_contract,
    test_gradle_comparison_hides_unlisted_preset_rows,
    test_dependencies_check_report_and_presets,
    test_dependencies_check_ios_report_and_log,
    test_default_config_check,
    test_default_config_save_file_native,
]


RELEASE_ONLY_TESTS = {
    # These checks intentionally compare the current worktree with the
    # immutable release manifest.  They belong to the release gate, not to a
    # normal local logic run while a new change is still uncommitted.
    "test_release_payload_sync",
    "test_windows_update_http_smoke",
}


def run_tests(selected: Iterable[Callable[[], None]]) -> List[HarnessResult]:
    results: List[HarnessResult] = []
    for test in selected:
        try:
            test()
            results.append(HarnessResult(test.__name__, True, "ok"))
        except Exception as exc:  # pragma: no cover - harness should surface the failure directly
            results.append(HarnessResult(test.__name__, False, str(exc)))
    return results


def main() -> int:
    parser = argparse.ArgumentParser(description="EventInspector local harness")
    parser.add_argument("--json", action="store_true", help="Emit JSON results")
    parser.add_argument("--only", nargs="*", default=[], help="Run only named tests")
    parser.add_argument(
        "--profile",
        choices=("local", "release"),
        default="local",
        help="local skips worktree-vs-release gates; release runs every test (default: local)",
    )
    args = parser.parse_args()

    selected = TESTS
    if args.only:
        wanted = set(args.only)
        selected = [test for test in TESTS if test.__name__ in wanted]
        missing = wanted - {test.__name__ for test in selected}
        if missing:
            print(f"Unknown test name(s): {', '.join(sorted(missing))}", file=sys.stderr)
            return 2
    elif args.profile == "local":
        selected = [test for test in TESTS if test.__name__ not in RELEASE_ONLY_TESTS]

    results = run_tests(selected)
    failures = [result for result in results if not result.passed]

    if args.json:
        print(json.dumps([result.__dict__ for result in results], indent=2, ensure_ascii=False))
    else:
        for result in results:
            status = "PASS" if result.passed else "FAIL"
            print(f"{status} {result.name}: {result.message}")

    if failures:
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
