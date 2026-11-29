"""설치 코드 페이지 만들기: dist/ 의 Code.gs · App.html · appsscript.json 을 복사용 페이지에 싣는다.
사용: python3 tools/build_install.py [출력 폴더]   → 출력 폴더/hr-install-code.html"""
import os, sys, json
here = os.path.dirname(os.path.abspath(__file__))
dist = os.path.join(os.path.dirname(here), 'dist')
out_dir = sys.argv[1] if len(sys.argv) > 1 else os.environ.get('DEMO_OUT', here)
files = []
for fn, kind in (('Code.gs', 'script'), ('App.html', 'html'), ('appsscript.json', 'json')):
    code = open(os.path.join(dist, fn), encoding='utf8').read()
    name, ext = os.path.splitext(fn)
    files.append({'file': fn, 'name': name, 'ext': ext, 'kind': kind, 'code': code,
                  'size': len(code.encode('utf8')), 'lines': code.count('\n') + 1})
payload = json.dumps(files, ensure_ascii=False).replace('<', '\\u003c')
tpl = open(os.path.join(here, 'install.tpl.html'), encoding='utf8').read()
os.makedirs(out_dir, exist_ok=True)
open(os.path.join(out_dir, 'hr-install-code.html'), 'w', encoding='utf8').write(tpl.replace('/*FILES*/', payload, 1))
print('install →', os.path.join(out_dir, 'hr-install-code.html'))
