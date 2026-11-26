#!/usr/bin/env python3
"""Package the existing Python generator for a static GitHub Pages deployment."""
from pathlib import Path
import hashlib
import json
import re
import shutil
import urllib.request
import zipfile

ROOT = Path(__file__).resolve().parent
DIST = ROOT / 'dist'
WHEEL = 'xlsxwriter-3.3.4-py3-none-any.whl'
WHEEL_URL = 'https://files.pythonhosted.org/packages/a4/f4/42d98147a0e3e2ae905a1c51bd6fcac1e551e4223b35fbf5d9769f59ffb6/' + WHEEL
WHEEL_SHA256 = 'da62fecb24fdd0f003c874c86109b9e1245ae89533052745ab85a085eb2b04d7'


def main():
    if DIST.exists():
        shutil.rmtree(DIST)
    shutil.copytree(ROOT / 'static', DIST)
    # Version module imports together so browsers never mix editor releases.
    module_version = hashlib.sha256(b''.join(file.read_bytes() for file in sorted((DIST).glob('*.m*js')))
                                    + (DIST / 'app.js').read_bytes()).hexdigest()[:12]
    for file in [DIST / 'app.js', *DIST.glob('*.mjs')]:
        file.write_text(re.sub(r"(['\"])(\./[^'\"]+\.(?:mjs|js))\1",
                               lambda match: f'{match[1]}{match[2]}?v={module_version}{match[1]}', file.read_text()))
    index = DIST / 'index.html'
    style_version = hashlib.sha256((DIST / 'style.css').read_bytes()).hexdigest()[:12]
    index.write_text(index.read_text()
                     .replace('<html lang="en">', '<html lang="en" data-runtime="browser">')
                     .replace('./app.js"', f'./app.js?v={module_version}"')
                     .replace('./style.css"', f'./style.css?v={style_version}"'))
    vendor = DIST / 'vendor'
    vendor.mkdir()
    with urllib.request.urlopen(WHEEL_URL, timeout=60) as response:
        wheel = response.read()
    if hashlib.sha256(wheel).hexdigest() != WHEEL_SHA256:
        raise ValueError('XlsxWriter wheel checksum did not match.')
    (vendor / WHEEL).write_bytes(wheel)
    with zipfile.ZipFile(vendor / 'architect.zip', 'w', zipfile.ZIP_DEFLATED) as archive:
        for file in sorted((ROOT / 'architect').iterdir()):
            if file.suffix in ('.py', '.json'):
                archive.write(file, file.relative_to(ROOT))
    (DIST / 'runtime.json').write_text(json.dumps({'archives': ['./vendor/architect.zip', './vendor/' + WHEEL]}))
    (DIST / '.nojekyll').touch()
    print(f'GitHub Pages files: {DIST}')


if __name__ == '__main__':
    main()
