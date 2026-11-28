"""Сглобява index.html от src/template.html, src/core.js и src/ui.js.
Употреба (от корена на хранилището):  python3 src/build.py
"""
from pathlib import Path
src = Path(__file__).parent
t = (src / 'template.html').read_text(encoding='utf-8')
core = (src / 'core.js').read_text(encoding='utf-8')
ui = (src / 'ui.js').read_text(encoding='utf-8')
assert '</script' not in core + ui
(src.parent / 'index.html').write_text(t.replace('/*CORE*/', core).replace('/*UI*/', ui), encoding='utf-8')
print('index.html е обновен')
