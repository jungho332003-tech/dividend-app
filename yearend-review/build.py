"""
한 파일 설치본 만들기: python3 build.py
  dist/Code.gs          스크립트 9개를 하나로 합친 파일
  dist/App.html         웹앱 화면 (압축본. node와 npm install이 되어 있으면 tools/minify.mjs로 압축, 아니면 그대로 복사)
  dist/appsscript.json
  dist/demo.html        예시 데이터로 바로 열어보는 화면 (App.html + demo/Mock.js)
  dist/install.html     설치 코드 복사 페이지 (Code.gs, App.html 2개)
"""
import re
import json, os, shutil, subprocess

HERE = os.path.dirname(os.path.abspath(__file__))
ORDER = ['Config', 'Setup', 'People', 'Events', 'Notice', 'Rules', 'Files', 'Admin', 'WebApp']

def read(name):
    with open(os.path.join(HERE, name), encoding='utf-8') as f:
        return f.read()

def write(name, text):
    with open(os.path.join(HERE, 'dist', name), 'w', encoding='utf-8') as f:
        f.write(text)

parts = [
    '/**\n'
    ' * 연말정산 검토 관리 - 한 파일 설치본 (build.py로 자동 생성, 직접 고치지 말고 원본 .gs 파일을 고친 뒤 다시 생성)\n'
    ' * Apps Script의 Code.gs 내용을 전부 지우고 이 파일 전체를 붙여넣으세요.\n'
    ' */\n'
]
for name in ORDER:
    parts.append(f'\n// ===================================================================\n// {name}.gs\n// ===================================================================\n\n')
    parts.append(read(name + '.gs').rstrip() + '\n')
code = ''.join(parts)

os.makedirs(os.path.join(HERE, 'dist'), exist_ok=True)
write('Code.gs', code)
shutil.copyfile(os.path.join(HERE, 'appsscript.json'), os.path.join(HERE, 'dist', 'appsscript.json'))

# 화면은 압축해서 내보낸다 (원본 App.html은 읽기 쉽게 둔다). 압축 도구가 없으면 그대로 복사
try:
    subprocess.run(['node', os.path.join(HERE, 'tools', 'minify.mjs'), os.path.join(HERE, 'App.html'), os.path.join(HERE, 'dist', 'App.html')],
                   check=True, cwd=HERE, capture_output=True, text=True)
except (OSError, subprocess.CalledProcessError) as e:
    print('압축 건너뜀 (cd yearend-review && npm install 후 다시 실행하면 압축됩니다):', getattr(e, 'stderr', '') or e)
    shutil.copyfile(os.path.join(HERE, 'App.html'), os.path.join(HERE, 'dist', 'App.html'))
# 어느 버전이 배포됐는지 화면(진단 줄)에서 확인할 수 있게 만든 시각(한국 시간)을 넣는다
import datetime
build = (datetime.datetime.utcnow() + datetime.timedelta(hours=9)).strftime('%m%d-%H%M')
app = read('dist/App.html').replace('__BUILD__', build)
write('App.html', app)
assert '<!-- MOCK -->' in app
# 예시 화면(아티팩트)은 글꼴 파일을 구글 폰트에서만 받을 수 있어 Pretendard 대신 Noto Sans KR을 쓴다 (인사팀 주간보고 예시 화면과 같다)
PRET = re.search(r'<link rel="preconnect" href="https://cdn.jsdelivr.net" crossorigin>\n(?:<!--.*-->\n)?<link rel="stylesheet" href="https://cdn.jsdelivr.net/gh/orioncactus/pretendard[^>]*>', app)
assert PRET, 'Pretendard 글꼴 줄을 찾지 못했습니다'
NOTO = ('<link rel="preconnect" href="https://fonts.googleapis.com">\n<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>\n'
        '<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Noto+Sans+KR:wght@400;500;600;700;800&display=swap">')
write('demo.html', app.replace(PRET.group(0), NOTO).replace('<!-- MOCK -->', '<script>\n' + read('demo/Mock.js') + '</script>'))

# appsscript.json은 붙여넣지 않아도 된다: 새 프로젝트 기본값(V8)으로 돌고, 시간대는 코드가 한국 시간으로 고정한다
files = []
for file, name, ext, kind, text in [
    ('Code.gs', 'Code', '.gs', 'script', code),
    ('App.html', 'App', '.html', 'html', app),
]:
    files.append({'name': name, 'ext': ext, 'file': file, 'kind': kind, 'code': text,
                  'lines': text.count('\n') + 1, 'size': len(text.encode('utf-8'))})
# </script> 가 JSON 안에 있으면 페이지가 깨지므로 < 를 이스케이프
payload = json.dumps(files, ensure_ascii=False).replace('<', '\\u003c')
write('install.html', read('demo/install_template.html').replace('__BUILD__', build).replace('__FILES__', payload))
print('dist/ 생성 완료')
