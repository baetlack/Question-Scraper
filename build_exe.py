"""Build a self-contained Windows x64 GUI EXE and a distributable ZIP."""
from __future__ import annotations

import importlib.metadata
import os
import platform
import shutil
import struct
import subprocess
import sys
import zipfile
from pathlib import Path

from driver_manager import DRIVER_DIR, prepare_bundled_driver, sha256

APP_NAME = '题库抓取工具'
RELEASE_NAME = 'Question-Scraper-v7.0-Windows-x64'
ROOT = Path(__file__).resolve().parent


def run(cmd):
    print('\n> ' + subprocess.list2cmdline([str(x) for x in cmd]), flush=True)
    subprocess.check_call([str(x) for x in cmd], cwd=ROOT)


def collect_notices(target, driver_path):
    """Keep installed package license/notice files and exact build versions."""
    target.mkdir(parents=True, exist_ok=True)
    driver_target = target / 'ChromeDriver'
    driver_target.mkdir(exist_ok=True)
    for name in ('LICENSE.chromedriver', 'THIRD_PARTY_NOTICES.chromedriver'):
        shutil.copy2(driver_path.parent / name, driver_target / name)
    rows = []
    for dist in sorted(importlib.metadata.distributions(), key=lambda d: (d.metadata.get('Name') or '').lower()):
        name = dist.metadata.get('Name') or 'unknown'
        safe_name = ''.join(c if c.isalnum() or c in '-_.' else '_' for c in name)
        rows.append(f'{name}=={dist.version}')
        for item in dist.files or ():
            parts = Path(str(item)).parts
            if not parts or '..' in parts or Path(str(item)).is_absolute():
                continue
            base = parts[-1].lower()
            if not (base.startswith(('license', 'licence', 'copying', 'notice', 'copyright', 'third_party')) or any(p.lower() == 'licenses' for p in parts[:-1])):
                continue
            source = Path(dist.locate_file(item))
            if source.is_file():
                dest = target / 'Python-packages' / safe_name / Path(*parts)
                dest.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(source, dest)
    (target / 'installed-packages.txt').write_text('\n'.join(rows)+'\n', encoding='utf-8')
    base = Path(sys.base_prefix)
    for filename in ('LICENSE.txt', 'LICENSE', 'NOTICE.txt'):
        if (base / filename).is_file():
            dest = target / 'Python' / filename
            dest.parent.mkdir(exist_ok=True)
            shutil.copy2(base / filename, dest)
    tcl = base / 'tcl'
    if tcl.is_dir():
        for source in tcl.rglob('*'):
            if source.is_file() and source.name.lower().startswith(('license', 'licence', 'notice')):
                dest = target / 'Tcl-Tk' / source.relative_to(tcl)
                dest.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(source, dest)
    (target / 'README.txt').write_text('License and notice files found in the build environment. Review all upstream license obligations before redistributing.\n', encoding='utf-8')


def build_exe():
    if os.name != 'nt' or struct.calcsize('P') != 8 or platform.machine().lower() not in ('amd64','x86_64') or sys.version_info < (3, 10):
        print('[ERROR] Build on Windows x64 with 64-bit Python 3.10+ (3.11 recommended).')
        return 2
    try:
        print('[1/4] Installing/checking dependencies...', flush=True)
        offline = os.environ.get('QS_OFFLINE') == '1'
        wheelhouse = ROOT / 'wheelhouse'
        if offline:
            marker = wheelhouse / 'python-version.txt'
            expected = f'{sys.version_info.major}.{sys.version_info.minor} win_amd64'
            if not marker.is_file() or marker.read_text(encoding='ascii').strip() != expected:
                raise ValueError('Offline wheelhouse missing or incompatible. Run prepare_offline.bat first.')
        pip_args = ['--no-index', '--find-links', str(wheelhouse)] if offline else []
        run([sys.executable, '-m', 'pip', 'install', *pip_args, '-r', 'requirements-build.txt'])
        run([sys.executable, '-m', 'pip', 'check'])
        print('[2/4] Preparing bundled driver and notices...', flush=True)
        for folder in ('build', 'dist'):
            if (ROOT / folder).exists():
                shutil.rmtree(ROOT / folder)
        stage = ROOT / 'build' / 'bundle'
        driver = prepare_bundled_driver(ROOT, stage / DRIVER_DIR)
        notices = stage / 'third_party'
        collect_notices(notices, driver)
        print('[3/4] Building single-file GUI EXE...', flush=True)
        run([sys.executable, '-m', 'PyInstaller', '--clean', '--noconfirm',
             f'--name={APP_NAME}', '--onefile', '--windowed', '--noupx',
             '--collect-all=selenium', '--copy-metadata=selenium',
             '--version-file=version_info.txt', '--hidden-import=docx',
             '--hidden-import=openpyxl', '--hidden-import=chrome_env',
             '--hidden-import=driver_manager',
             f'--add-data={driver.parent};{DRIVER_DIR.as_posix()}',
             f'--add-data={notices};third_party', 'main.py'])
        dist = ROOT / 'dist'
        exe = dist / f'{APP_NAME}.exe'
        if not exe.is_file():
            raise FileNotFoundError(exe)
        print('[4/4] Creating Release ZIP and SHA-256...', flush=True)
        shutil.copytree(notices, dist / 'third_party', dirs_exist_ok=True)
        shutil.copy2(ROOT / 'README_EXE.txt', dist / 'README_EXE.txt')
        package = dist / f'{RELEASE_NAME}.zip'
        with zipfile.ZipFile(package, 'w', compression=zipfile.ZIP_DEFLATED, compresslevel=6) as archive:
            for path in [exe, dist / 'README_EXE.txt', *sorted((dist / 'third_party').rglob('*'))]:
                if path.is_file():
                    archive.write(path, f'{RELEASE_NAME}/{path.relative_to(dist).as_posix()}')
        (dist / f'{RELEASE_NAME}.sha256').write_text(f'{sha256(package)}  {package.name}\n', encoding='ascii')
        print(f'[OK] EXE: {exe}\n[OK] Release ZIP: {package}\n[OK] Target PC needs Chrome, not Python.')
        return 0
    except (OSError, ValueError, KeyError, zipfile.BadZipFile, subprocess.CalledProcessError) as exc:
        print(f'[ERROR] Build failed: {exc}', file=sys.stderr)
        return 1


if __name__ == '__main__':
    raise SystemExit(build_exe())
