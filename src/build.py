"""src의 세 파일을 합쳐 index.html을 만듭니다. 실행: python src/build.py"""
from pathlib import Path
src = Path(__file__).parent
page = (src / 'page.html').read_text(encoding='utf8')
for key, name in (('/*CORE*/', 'core.js'), ('/*UI*/', 'ui.js')):
    code = (src / name).read_text(encoding='utf8')
    assert '</script' not in code
    page = page.replace(key, code)
(src.parent / 'index.html').write_text(page, encoding='utf8', newline='\n')
