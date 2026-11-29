"""Build an isolated GAS upload directory and static preview without live URLs."""
import argparse
import re
import shutil
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
parser = argparse.ArgumentParser()
parser.add_argument('destination', type=Path)
parser.add_argument('--gas-url', help='URL of the new sandbox web app')
args = parser.parse_args()
if args.gas_url and not re.fullmatch(r'https://script\.google\.com/macros/s/[\w-]+/exec', args.gas_url):
    parser.error('Use a sandbox Apps Script /exec URL.')
live_url = re.search(r'https://script\.google\.com/macros/s/[\w-]+/exec', (ROOT / 'index.html').read_text())[0]
if args.gas_url == live_url:
    parser.error('The production endpoint is excluded from the validation bundle.')
destination = args.destination.resolve()
destination.mkdir(parents=True, exist_ok=True)
gas = destination / 'gas'
web = destination / 'web'
gas.mkdir(exist_ok=True)
web.mkdir(exist_ok=True)
for name in ('コード.js', '当日キャンセル.js', 'appsscript.json'):
    shutil.copy2(ROOT / 'gas' / name, gas / name)
shutil.copy2(ROOT / 'staff.html', gas / 'Staff.html')
for name in ('index.html', 'giftcard-check.html', 'giftcard-guide.html', 'manifest.webmanifest'):
    content = (ROOT / name).read_text()
    (web / name).write_text(content.replace(live_url, args.gas_url or '/sandbox-gas'))
for name in ('images', 'assets'):
    shutil.copytree(ROOT / name, web / name, dirs_exist_ok=True)
# The existing issue page expects a CSV. The sandbox uses an empty fixture.
(web / 'customers.csv').write_text('電話番号,氏名\n')
