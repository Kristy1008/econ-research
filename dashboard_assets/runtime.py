"""Local environment setup shared by the workstation scripts."""
from importlib.util import find_spec
from pathlib import Path
import subprocess
import sys
import venv

ROOT = Path(__file__).resolve().parents[1]
BLOOMBERG_INDEX = 'https://blpapi.bloomberg.com/repository/releases/python/simple/'


def ensure_packages(offline):
    """Prefer an already provisioned interpreter. Bootstrap only inside this checkout."""
    required = ['numpy', 'pandas', 'pyarrow', 'yaml', 'xlsxwriter', 'openpyxl', 'plotly']
    if not offline:
        required.append('blpapi')
    if all(find_spec(module) is not None for module in required):
        return
    env = ROOT / '.venv'
    python = env / ('Scripts/python.exe' if sys.platform == 'win32' else 'bin/python')
    if not python.exists():
        print('Preparing a local Python environment in .venv ...', flush=True)
        venv.create(env, with_pip=True)
    missing = subprocess.check_output(
        [str(python), '-c', 'import importlib.util as u, sys; print(*(x for x in sys.argv[1:] if u.find_spec(x) is None))', *required],
        text=True).split()
    pip = [str(python), '-m', 'pip', 'install']
    if any(x != 'blpapi' for x in missing):
        subprocess.run([*pip, '-r', str(ROOT / 'requirements.txt')], check=True)
    if 'blpapi' in missing:
        subprocess.run([*pip, '--index-url', BLOOMBERG_INDEX, 'blpapi'], check=True)
    if Path(sys.prefix).resolve() != env.resolve():
        raise SystemExit(subprocess.call([str(python), str(Path(sys.argv[0]).resolve()), *sys.argv[1:]]))
