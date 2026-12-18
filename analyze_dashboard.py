"""Render the conditions monitor from analyze.py output, without Bloomberg."""
import json
import hashlib

if __name__ == '__main__':
    from dashboard_assets.runtime import ensure_packages
    ensure_packages(offline=True)

from plotly.offline import get_plotlyjs
from pull_data import ROOT, ASSETS, load, BOOK


def build():
    folder = ROOT / load()['output_dir']
    artifact = folder / 'analysis' / 'signals.json'
    if not artifact.exists():
        raise SystemExit('Run analyze.py first.')
    data = json.loads(artifact.read_text(encoding='utf8'))
    run = json.loads((folder / '.cache' / 'run.json').read_text(encoding='utf8'))
    if run['token'] != data['token'] or data['book'] != hashlib.sha256(BOOK.read_bytes()).hexdigest():
        raise SystemExit('Workbook or source data changed. Run analyze.py again.')
    page = (ASSETS / 'conditions.html.in').read_text(encoding='utf8')
    payload = json.dumps(data, ensure_ascii=False, allow_nan=False, separators=(',', ':')).replace('</', '<\\/')
    page = page.replace('__PLOTLY__', get_plotlyjs()).replace('__DATA__', payload)
    target = folder / 'Economic_Conditions.html'
    temp = target.with_suffix('.partial')
    temp.write_text(page, encoding='utf8')
    temp.replace(target)
    print('Open', target)


if __name__ == '__main__':
    build()
