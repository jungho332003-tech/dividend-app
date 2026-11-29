"""예시 화면(데모) 만들기: App.html 의 <!-- MOCK --> 자리에 가짜 서버(mock.html)를 넣는다.
사용: python3 tools/build_demo.py [출력 폴더]   → 출력 폴더/hr-app-demo.html (+ 테스트용 hr-app-test.html)"""
import os, sys
here = os.path.dirname(os.path.abspath(__file__))
root = os.path.dirname(here)
out_dir = sys.argv[1] if len(sys.argv) > 1 else os.environ.get('DEMO_OUT', here)
app = open(os.path.join(root, 'App.html'), encoding='utf8').read()
mock = open(os.path.join(here, 'mock.html'), encoding='utf8').read().rstrip('\n')
PRET = '<link rel="stylesheet" href="https://cdn.jsdelivr.net/gh/orioncactus/pretendard@v1.3.9/dist/web/variable/pretendardvariable-dynamic-subset.min.css">'
NOTO = ('<link rel="preconnect" href="https://fonts.googleapis.com">\n<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>\n'
        '<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Noto+Sans+KR:wght@400;500;600;700;800&display=swap">')
assert app.count(PRET) == 1 and app.count('<!-- MOCK -->') == 1
html = app.replace(PRET, NOTO).replace('<!-- MOCK -->', mock)
os.makedirs(out_dir, exist_ok=True)
# 웹앱은 doGet 이 viewport 를 붙인다 → 화면 점검용 파일에도 붙여 휴대폰 화면이 제대로 보이게 (게시본은 게시할 때 붙는다)
VIEWPORT = '<meta name="viewport" content="width=device-width, initial-scale=1">\n'
for name in ('hr-app-demo.html', 'hr-app-test.html'):
    open(os.path.join(out_dir, name), 'w', encoding='utf8').write((VIEWPORT if name == 'hr-app-test.html' else '') + html)
print('demo →', os.path.join(out_dir, 'hr-app-demo.html'))
