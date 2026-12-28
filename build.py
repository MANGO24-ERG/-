# page.html + jszip + core.js → 더블클릭해서 여는 파일 하나
import pathlib
d = pathlib.Path(__file__).parent
html = (d / 'page.html').read_text('utf-8')
for tag, name in (('/*JSZIP*/', 'jszip.min.js'), ('/*CORE*/', 'core.js')):
    html = html.replace(tag, (d / name).read_text('utf-8'))
(d / '교환반품_자동입력.html').write_text(html, 'utf-8')
