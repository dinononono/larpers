"""Assemble the offline workbook review demo from the checked-in frontend."""

from base64 import b64encode
from pathlib import Path


ROOT = Path(__file__).resolve().parent
SRC = ROOT / 'src'


def read(filename):
    return (SRC / filename).read_text(encoding='utf-8')


def replace_once(text, marker, content):
    if text.count(marker) != 1:
        raise ValueError(f'Expected one template marker {marker!r}')
    return text.replace(marker, content, 1)


layout = read('layout.html')
font = b64encode((SRC / 'fonts' / 'montserrat-latin.woff2').read_bytes()).decode('ascii')
font_license = (ROOT / 'licenses' / 'montserrat-OFL.txt').read_text(encoding='utf-8')
css = replace_once(read('styles.css'), '__MONTSERRAT_BASE64__', font)
styles = f"<style>\n/*\n{font_license}*/\n{css}</style>"
app = replace_once(read('app.js'), '// DEMO_ASSETS\n', read('demo-assets.js'))
scripts = f"<script>{read('vendor/fflate.js')}</script>\n<script>{app}</script>"
html = replace_once(layout, '<!-- STYLES -->', styles)
html = replace_once(html, '<!-- SCRIPTS -->', scripts)
output = ROOT / 'dist' / 'index.html'
output.parent.mkdir(exist_ok=True)
output.write_text(html, encoding='utf-8', newline='\n')
