# direct.html + 빈 양식(templates/) → 교환반품_직접입력.html (결과 파일은 저장소에 올리지 않는다)
import base64, json, pathlib
d = pathlib.Path(__file__).parent
t = {c: base64.b64encode((d / 'templates' / f'{c}.xlsx').read_bytes()).decode() for c in ('갓', '엠티', '피파')}
for src, out in (('direct.html', '교환반품_직접입력.html'), ('dashboard.html', '교환반품_대시보드.html')):
    html = (d / src).read_text('utf-8')
    for tag, name in (('/*JSZIP*/', 'jszip.min.js'), ('/*CORE*/', 'core.js')):
        html = html.replace(tag, (d / name).read_text('utf-8'))
    html = html.replace('/*TEMPLATES*/null', json.dumps(t, ensure_ascii=False))
    (d / out).write_text(html, 'utf-8')
