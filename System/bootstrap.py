"""Launch from a fresh extraction. Dependencies are isolated if installation is needed."""
import subprocess
import sys
import os
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent
ENV = ROOT / '.venv'
EXE = ENV / ('Scripts/python.exe' if os.name == 'nt' else 'bin/python')

def ready(python):
    test = 'import openpyxl, sqlite3; assert openpyxl.__version__.startswith("3.1.")'
    return subprocess.call([str(python), '-c', test], stderr=subprocess.DEVNULL) == 0

def launch():
    os.chdir(ROOT)
    if sys.version_info < (3, 10):
        sys.exit('ParcelGuard needs Python 3.10 or newer. See Start Here.txt.')
    python = sys.executable
    if EXE.is_file() and ready(EXE):
        python = EXE
    elif not ready(python):
        print('Setting up openpyxl in the local .venv folder. Internet access is needed once.', flush=True)
        subprocess.check_call([python, '-m', 'venv', str(ENV)])
        python = str(EXE)
        subprocess.check_call([python, '-m', 'pip', 'install', '-r', 'requirements.txt'])
    args = sys.argv[1:]
    if args[:1] == ['generator']:
        args = args[1:]
        target = 'sample_generator/generate.py'
    else:
        target = 'main.py'
    if os.name == 'nt':
        sys.exit(subprocess.call([python, target, *args]))
    os.execv(python, [python, target, *args])

if __name__ == '__main__':
    launch()
