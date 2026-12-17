"""Run this file with Bloomberg Desktop signed in. No command line options required."""
import argparse
from importlib.util import find_spec
from pathlib import Path
import subprocess
import sys
import venv
import webbrowser

ROOT = Path(__file__).resolve().parent
BLOOMBERG_INDEX = 'https://blpapi.bloomberg.com/repository/releases/python/simple/'


def ensure_packages(offline):
    """Prefer an already provisioned interpreter. Bootstrap only inside this checkout."""
    required = ['pandas', 'pyarrow', 'yaml', 'xlsxwriter', 'openpyxl', 'plotly']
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


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--no-open', action='store_true', help='Build without opening a browser')
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument('--offline', action='store_true', help='Use saved Bloomberg data only')
    mode.add_argument('--refresh', action='store_true', help='Reload chart history and retry failed export requests')
    args = parser.parse_args()
    ensure_packages(args.offline)

    import pull_data
    import dashboard

    config, _ = pull_data.load(pull_data.CFG)
    folder = ROOT / config['output_dir']
    _, end = pull_data.bounds(config)
    print('1/2  Updating the dated Excel and Parquet panel ...', flush=True)
    options = ['--end', end]
    if args.offline:
        options.append('--offline')
    if args.refresh:
        options.append('--retry-failed')
    pull_data.main(options)
    print('2/2  Loading the review universe and building the dashboard ...', flush=True)
    dashboard.prepare(folder, end, offline=args.offline, refresh=args.refresh)
    page = dashboard.build(folder, end, offline=True)
    if not args.no_open:
        webbrowser.open(page.resolve().as_uri())


if __name__ == '__main__':
    try:
        main()
    except PermissionError as exc:
        raise SystemExit(f'Check write access and close open output workbooks. {exc}') from exc
    except subprocess.CalledProcessError as exc:
        raise SystemExit('Python environment setup failed. See README.md for company installation options.') from exc
    except (ConnectionError, TimeoutError, ImportError, RuntimeError, ValueError) as exc:
        raise SystemExit(f'Build stopped. {exc}') from exc
