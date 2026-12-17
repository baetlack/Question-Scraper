"""Windows source/build entry point and optional offline wheelhouse preparation."""
from __future__ import annotations

import os
import platform
from pathlib import Path
import struct
import shutil
import tempfile
import subprocess
import sys
import venv

ROOT = Path(__file__).resolve().parent


def run(cmd):
    subprocess.check_call([str(x) for x in cmd], cwd=ROOT)


def main():
    if os.name != 'nt' or sys.version_info < (3, 10) or struct.calcsize('P') != 8 or platform.machine().lower() not in ('amd64', 'x86_64'):
        print('[ERROR] Requires Windows and 64-bit Python 3.10+ (3.11 recommended).')
        return 1
    mode = sys.argv[1] if len(sys.argv) > 1 else 'run'
    if mode not in ('run', 'build', 'download'):
        print('[ERROR] Unknown mode. Use run, build, or download.')
        return 1
    wheelhouse = ROOT / 'wheelhouse'
    if mode == 'download':
        # Keep the previous working cache if the download fails. Never mix wheels from old runs.
        with tempfile.TemporaryDirectory(dir=ROOT, prefix='.wheelhouse-') as tmp:
            staging = Path(tmp) / 'wheelhouse'
            staging.mkdir()
            run([sys.executable, '-m', 'pip', 'download', '--only-binary=:all:', '-r', 'requirements-build.txt', '-d', staging])
            (staging / 'python-version.txt').write_text(f'{sys.version_info.major}.{sys.version_info.minor} win_amd64\n', encoding='ascii')
            if wheelhouse.exists():
                shutil.rmtree(wheelhouse)
            staging.rename(wheelhouse)
        print('[OK] Wheelhouse prepared. Copy it with the source project.')
        return 0
    offline = os.environ.get('QS_OFFLINE') == '1'
    if offline and not wheelhouse.is_dir():
        print('[ERROR] wheelhouse directory missing. Run prepare_offline.bat on an online Windows PC first.')
        return 1
    if offline:
        marker = wheelhouse / 'python-version.txt'
        expected = f'{sys.version_info.major}.{sys.version_info.minor} win_amd64'
        if not marker.is_file() or marker.read_text(encoding='ascii').strip() != expected:
            print('[ERROR] Wheelhouse Python version/architecture does not match.')
            return 1
    env_dir = ROOT / '.venv'
    python = env_dir / 'Scripts' / 'python.exe'
    if not python.is_file():
        print('[INFO] Creating isolated Python environment...')
        venv.EnvBuilder(with_pip=True).create(env_dir)
    run([python, '-c', 'import sys,struct; assert sys.version_info[:2] == '+repr(sys.version_info[:2])+' and struct.calcsize("P") == 8'])
    if mode == 'build':
        run([python, 'build_exe.py'])
    else:
        args = ['--no-index', '--find-links', str(wheelhouse)] if offline else []
        run([python, '-m', 'pip', 'install', *args, '-r', 'requirements.txt'])
        run([python, '-m', 'pip', 'check'])
        run([python, 'main.py'])
    return 0


if __name__ == '__main__':
    try:
        raise SystemExit(main())
    except (OSError, subprocess.CalledProcessError, ValueError) as exc:
        print(f'[ERROR] {exc}', file=sys.stderr)
        raise SystemExit(1)
