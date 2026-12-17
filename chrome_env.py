#!/usr/bin/env python
# -*- coding: utf-8 -*-

"""Chrome / Selenium 运行环境检测。"""

from __future__ import annotations

import importlib.metadata
import os
import platform
import re
import shutil
import subprocess
import sys
from pathlib import Path

from driver_manager import create_chrome


def _run_version_command(executable: str) -> str:
    creationflags = 0
    if os.name == "nt":
        creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    try:
        result = subprocess.run(
            [executable, "--version"],
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            encoding="utf-8",
            errors="ignore",
            timeout=8,
            creationflags=creationflags,
            check=False,
        )
        return (result.stdout or "").strip()
    except Exception:
        return ""


def _windows_registry_chrome():
    if os.name != "nt":
        return None, ""
    try:
        import winreg
    except ImportError:
        return None, ""

    version = ""
    for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
        for key_name in (
            r"SOFTWARE\Google\Chrome\BLBeacon",
            r"SOFTWARE\WOW6432Node\Google\Chrome\BLBeacon",
        ):
            try:
                with winreg.OpenKey(hive, key_name) as key:
                    value, _ = winreg.QueryValueEx(key, "version")
                    if value:
                        version = str(value)
                        break
            except OSError:
                continue
        if version:
            break

    for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
        for key_name in (
            r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe",
            r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe",
        ):
            try:
                with winreg.OpenKey(hive, key_name) as key:
                    value, _ = winreg.QueryValueEx(key, None)
                    path = Path(str(value).strip('"'))
                    if path.exists():
                        return str(path), version
            except OSError:
                continue
    return None, version


def locate_chrome():
    """返回 (chrome_path, version_hint)。"""
    reg_path, reg_version = _windows_registry_chrome()
    if reg_path:
        return reg_path, reg_version

    candidates = []
    if os.name == "nt":
        for env_name in ("PROGRAMFILES", "PROGRAMFILES(X86)", "LOCALAPPDATA"):
            root = os.environ.get(env_name)
            if root:
                candidates.append(Path(root) / "Google" / "Chrome" / "Application" / "chrome.exe")
    elif sys.platform == "darwin":
        candidates.extend(
            [
                Path("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"),
                Path.home() / "Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
            ]
        )
    else:
        for name in ("google-chrome", "google-chrome-stable", "chromium", "chromium-browser"):
            found = shutil.which(name)
            if found:
                candidates.append(Path(found))

    for candidate in candidates:
        if candidate.exists():
            return str(candidate), reg_version
    return None, reg_version


def _parse_version(text: str) -> str:
    match = re.search(r"(\d+(?:\.\d+){1,3})", text or "")
    return match.group(1) if match else ""


def chrome_version(path, hint=''):
    """On Windows read the PE version resource instead of launching Chrome."""
    if os.name != 'nt':
        return _parse_version(_run_version_command(path)) or hint
    try:
        import ctypes
        from ctypes import wintypes
        version = ctypes.WinDLL('version', use_last_error=True)
        get_size = version.GetFileVersionInfoSizeW
        get_size.argtypes = [wintypes.LPCWSTR, ctypes.POINTER(wintypes.DWORD)]
        get_size.restype = wintypes.DWORD
        read_info = version.GetFileVersionInfoW
        read_info.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, ctypes.c_void_p]
        read_info.restype = wintypes.BOOL
        query = version.VerQueryValueW
        query.argtypes = [ctypes.c_void_p, wintypes.LPCWSTR, ctypes.POINTER(ctypes.c_void_p), ctypes.POINTER(wintypes.UINT)]
        query.restype = wintypes.BOOL
        size = get_size(str(path), None)
        if size:
            buffer = ctypes.create_string_buffer(size)
            pointer, length = ctypes.c_void_p(), wintypes.UINT()
            if read_info(str(path), 0, size, buffer) and query(buffer, '\\', ctypes.byref(pointer), ctypes.byref(length)) and length.value >= 52:
                fields = ctypes.cast(pointer, ctypes.POINTER(wintypes.DWORD))
                if fields[0] == 0xFEEF04BD:
                    ms, ls = fields[2], fields[3]
                    return f'{ms >> 16}.{ms & 65535}.{ls >> 16}.{ls & 65535}'
    except (OSError, AttributeError, ValueError):
        pass
    return hint


def check_chrome_environment(launch_test: bool = True):
    """检测 Chrome、Selenium，并可真实启动一次无头 Chrome。

    返回字典，方便 GUI 展示和写日志。
    """
    result = {
        "ok": False,
        "platform": f"{platform.system()} {platform.release()}",
        "python_version": platform.python_version(),
        "chrome_found": False,
        "chrome_path": "",
        "chrome_version": "",
        "selenium_version": "",
        "driver_ok": False,
        "driver_version": "",
        "browser_version": "",
        "message": "",
        "details": [],
    }

    chrome_path, version_hint = locate_chrome()
    if chrome_path:
        result["chrome_found"] = True
        result["chrome_path"] = chrome_path
        result["chrome_version"] = chrome_version(chrome_path, version_hint)
        result["details"].append(f"Chrome 路径：{chrome_path}")
        if result["chrome_version"]:
            result["details"].append(f"Chrome 版本：{result['chrome_version']}")
        else:
            result["details"].append("Chrome 版本：已安装，但未能读取版本号")
    else:
        result["message"] = "未检测到 Google Chrome。请先安装 Chrome 后再试。"
        result["details"].append("Chrome：未检测到")
        return result

    try:
        result["selenium_version"] = importlib.metadata.version("selenium")
        result["details"].append(f"Selenium 版本：{result['selenium_version']}")
    except importlib.metadata.PackageNotFoundError:
        result["message"] = "未检测到 Selenium 运行组件。源码运行请先安装 requirements.txt。"
        result["details"].append("Selenium：未安装")
        return result

    if not launch_test:
        result["ok"] = True
        result["message"] = "Chrome 与 Selenium 基础环境检测通过。"
        return result

    driver = None
    try:
        from selenium import webdriver
        from selenium.common.exceptions import SessionNotCreatedException, WebDriverException

        options = webdriver.ChromeOptions()
        options.binary_location = chrome_path
        options.add_argument("--headless=new")
        options.add_argument("--window-size=800,600")
        options.add_argument("--disable-gpu")
        options.add_argument("--disable-notifications")
        options.add_argument("--no-first-run")
        options.add_argument("--no-default-browser-check")
        options.add_argument("--disable-extensions")

        driver = create_chrome(options, result["chrome_version"], log=result["details"].append)
        driver.set_page_load_timeout(12)
        driver.get("data:text/html,<html><title>QuestionScraperCheck</title><body>ok</body></html>")
        title = driver.title
        caps = driver.capabilities or {}
        result["browser_version"] = str(caps.get("browserVersion") or "")
        chrome_caps = caps.get("chrome") or {}
        raw_driver_version = str(chrome_caps.get("chromedriverVersion") or "")
        result["driver_version"] = raw_driver_version.split(" ", 1)[0]
        result["driver_ok"] = title == "QuestionScraperCheck"

        if result["browser_version"]:
            result["details"].append(f"实际启动的 Chrome：{result['browser_version']}")
        if result["driver_version"]:
            result["details"].append(f"ChromeDriver：{result['driver_version']}")
        result["details"].append("Selenium 启动测试：通过" if result["driver_ok"] else "Selenium 启动测试：未通过")

        if result["driver_ok"]:
            result["ok"] = True
            result["message"] = "Chrome 环境检测通过，可以开始抓取。"
        else:
            result["message"] = "Selenium 已启动 Chrome，但测试页面没有正常加载。"
    except Exception as exc:
        result["details"].append(f"Selenium 启动测试失败：{type(exc).__name__}: {exc}")
        # 不直接依赖异常类型，避免 Selenium 导入异常时二次报错。
        text = str(exc).lower()
        if "session not created" in text:
            result["message"] = "Chrome 会话创建失败，通常是浏览器/驱动版本或安全软件导致。"
        elif "unable to obtain driver" in text or "selenium manager" in text:
            result["message"] = "无法取得 ChromeDriver。请检查本地驱动版本、网络、代理或安全软件。"
        else:
            result["message"] = "Selenium 无法启动 Chrome。请查看运行日志中的详细错误。"
    finally:
        if driver is not None:
            try:
                driver.quit()
            except Exception:
                pass

    return result


if __name__ == "__main__":
    info = check_chrome_environment(launch_test=True)
    for line in info.get("details", []):
        print(line)
    print(info.get("message", ""))
    raise SystemExit(0 if info.get("ok") else 1)
