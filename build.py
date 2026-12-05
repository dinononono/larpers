"""Assemble the offline PermitDesk demo from the checked-in frontend."""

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
styles = f"<style>\n{read('styles.css')}</style>"
app = replace_once(read('app.js'), '// DEMO_ASSETS\n', read('demo-assets.js'))
scripts = f"<script>{read('vendor/fflate.js')}</script>\n<script>{app}</script>"
html = replace_once(layout, '<!-- STYLES -->', styles)
html = replace_once(html, '<!-- SCRIPTS -->', scripts)
output = ROOT / 'dist' / 'index.html'
output.parent.mkdir(exist_ok=True)
output.write_text(html, encoding='utf-8', newline='\n')
