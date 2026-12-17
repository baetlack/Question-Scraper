"""Local ChromeDriver selection shared by environment check and scraping."""
from __future__ import annotations

import hashlib
import os
import platform
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent
DRIVER_DIR = Path('drivers') / 'chromedriver-win64'
DRIVER_NAME = 'chromedriver.exe'
DRIVER_FILES = (DRIVER_NAME, 'LICENSE.chromedriver', 'THIRD_PARTY_NOTICES.chromedriver')
ARCHIVE_SHA256 = '81bf3c0fbf5ef54854ccd611c2a3c9ca951b5d9136d46f7aa828bc45e92c5ae8'
DRIVER_SHA256 = '59a5f389fe4930a356cdf132dac39408d6552c1c9de1f23cc72033889b43e543'


def sha256(path):
    with Path(path).open('rb') as stream:
        digest = hashlib.sha256()
        for chunk in iter(lambda: stream.read(1024 * 1024), b''):
            digest.update(chunk)
        return digest.hexdigest()


def prepare_bundled_driver(root=ROOT, target=None):
    """Extract only expected members of the original, checksum-checked archive."""
    root = Path(root)
    archive = root / 'drivers' / 'chromedriver-win64.zip'
    if sha256(archive) != ARCHIVE_SHA256:
        raise ValueError('Bundled ChromeDriver ZIP checksum mismatch')
    target = Path(target) if target is not None else root / DRIVER_DIR
    target.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=target.parent) as staging, zipfile.ZipFile(archive) as package:
        stage = Path(staging)
        for name in DRIVER_FILES:
            with package.open(f'chromedriver-win64/{name}') as src, (stage / name).open('wb') as dst:
                shutil.copyfileobj(src, dst)
        if sha256(stage / DRIVER_NAME) != DRIVER_SHA256:
            raise ValueError('Bundled ChromeDriver executable checksum mismatch')
        for name in DRIVER_FILES:
            os.replace(stage / name, target / name)
    return target / DRIVER_NAME


def major_version(value):
    match = re.search(r'\b(\d+)\.\d+\.\d+\.\d+\b', value or '')
    return int(match.group(1)) if match else None


def driver_version(path):
    try:
        result = subprocess.run([str(path), '--version'], capture_output=True,
                                text=True, encoding='utf-8', errors='replace', timeout=8,
                                creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0), check=True)
        match = re.search(r'\b(\d+\.\d+\.\d+\.\d+)\b', result.stdout)
        return match.group(1) if match else ''
    except (OSError, subprocess.SubprocessError):
        return ''


def local_candidates(log):
    if os.name != 'nt' or platform.machine().lower() not in ('amd64', 'x86_64'):
        return []
    # A maintainer/user can replace the driver beside the EXE without rebuilding.
    if getattr(sys, 'frozen', False):
        external = Path(sys.executable).resolve().parent / DRIVER_DIR / DRIVER_NAME
        embedded = Path(getattr(sys, '_MEIPASS', ROOT)) / DRIVER_DIR / DRIVER_NAME
        return list(dict.fromkeys([external, embedded]))
    external = ROOT / DRIVER_DIR / DRIVER_NAME
    if not external.is_file() and (ROOT / 'drivers' / 'chromedriver-win64.zip').is_file():
        try:
            prepare_bundled_driver()
        except (OSError, ValueError, KeyError, zipfile.BadZipFile) as exc:
            log(f'内置 ChromeDriver 解压失败，将尝试 Selenium Manager：{exc}')
    return [external]


def create_chrome(options, chrome_version='', log=print):
    """Use a compatible local driver, else let Selenium Manager resolve one.

    Keep the same driver selection for the headless test and the real browser.
    A matching major is a pre-check, not proof of session compatibility.
    """
    from selenium import webdriver
    from selenium.common.exceptions import WebDriverException
    from selenium.webdriver.chrome.service import Service

    chrome_major = major_version(chrome_version)
    for path in local_candidates(log):
        if not path.is_file():
            continue
        version = driver_version(path)
        driver_major = major_version(version)
        if not driver_major:
            log(f'无法读取本地 ChromeDriver 版本，跳过：{path}')
            continue
        if chrome_major is not None and chrome_major != driver_major:
            log(f'本地 ChromeDriver {version} 与 Chrome {chrome_version} 主版本不匹配，跳过。')
            continue
        log(f'尝试本地 ChromeDriver {version}：{path}')
        try:
            driver = webdriver.Chrome(service=Service(executable_path=str(path)), options=options)
        except (WebDriverException, OSError) as exc:
            log(f'本地 ChromeDriver 启动失败，尝试其他候选或 Selenium Manager：{exc}')
        else:
            log('ChromeDriver 来源：本地驱动')
            return driver
    log('ChromeDriver 来源：Selenium Manager（可能需要网络；也可能使用缓存或 PATH）')
    return webdriver.Chrome(options=options)
