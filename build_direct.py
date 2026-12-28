# direct.html + 빈 양식(templates/) → 교환반품_직접입력.html (결과 파일은 저장소에 올리지 않는다)
import base64, json, os, pathlib
from html import escape
d = pathlib.Path(__file__).parent
t = {c: base64.b64encode((d / 'templates' / f'{c}.xlsx').read_bytes()).decode() for c in ('갓', '엠티', '피파')}
# 회사 사이트 주소는 공개 저장소에 올리지 않고 밖의 파일에서 읽는다: [[이름, 주소, 색], ...]
f = pathlib.Path(os.environ.get('LINKS_FILE', '/mnt/project-files/tool/links.json'))
links = ''.join(f'<a href="{escape(u)}" target="_blank" rel="noopener noreferrer" style="background:{c}">{escape(n)} ↗</a>'
                for n, u, c in (json.loads(f.read_text('utf-8')) if f.exists() else []))
for src, out in (('direct.html', '교환반품_직접입력.html'), ('dashboard.html', '교환반품_대시보드.html')):
    html = (d / src).read_text('utf-8')
    for tag, name in (('/*JSZIP*/', 'jszip.min.js'), ('/*CORE*/', 'core.js')):
        html = html.replace(tag, (d / name).read_text('utf-8'))
    html = html.replace('/*TEMPLATES*/null', json.dumps(t, ensure_ascii=False))
    html = html.replace('<!--LINKS-->', links)
    (d / out).write_text(html, 'utf-8')
