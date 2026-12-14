// dist/App.html 압축: <style> 안은 csso, 앱 <script> 안은 terser. HTML 구조와 템플릿(<?!= boot ?>)은 건드리지 않는다.
// 쓰는 법: node tools/minify.mjs <입력 html> <출력 html>   (패키지: npm install, package.json 참고)
import fs from 'fs';
import { minify as minifyJs } from 'terser';
import { minify as minifyCss } from 'csso';

const [, , src, dst] = process.argv;
let html = fs.readFileSync(src, 'utf8');

html = html.replace(/<style>([\s\S]*?)<\/style>/, (m, css) => `<style>\n${minifyCss(css).css.replace(/}(?!})/g, '}\n')}</style>`);

// 앱 스크립트: 속성 없는 <script> 중 가장 큰 것. 맨 위 이름(화면의 onclick에서 부름)은 바꾸지 않는다.
// 한 줄이 아주 길면(10만 자) Apps Script 편집기·배포 과정에서 잘릴 수 있어 400자 안팎에서 줄을 나눈다.
const scripts = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)];
const main = scripts.sort((a, b) => b[1].length - a[1].length)[0];
const out = await minifyJs(main[1], { toplevel: false, compress: { passes: 2 }, mangle: true, format: { comments: false, max_line_len: 400 } });
if (/<\/script/i.test(out.code)) throw new Error('압축 결과에 </script>가 생겼습니다');
// Apps Script 웹앱은 화면 스크립트 안의 '//'를 주석으로 보고 그 줄 뒤를 지워 버리는 경우가 있다
// (실제 배포에서 "https://" 뒤가 잘려 스크립트가 깨졌다). 압축본에는 주석이 없으므로 '//'는 모두 문자열·정규식 안이다 → 같은 뜻인 '\/\/'로 쓴다.
if (/\\\/\//.test(out.code)) throw new Error("압축 결과에 '\\//'가 있어 안전하게 바꿀 수 없습니다");
out.code = out.code.replace(/\/\//g, '\\/\\/').replace(/\/\*/g, '\\/*');
// 눈에 안 보이는 글자·\u 이스케이프는 붙여넣기·배포 과정에서 바뀔 수 있어 쓰지 않는다 (원본에서 String.fromCharCode로 쓸 것)
const bad = out.code.match(/[\uFFFD\uFEFF\u200B-\u200F\u2028\u2029\u00A0]|\\u[0-9a-fA-F{]/);
if (bad) throw new Error(`압축 결과에 바뀌기 쉬운 글자가 있습니다: ${JSON.stringify(out.code.slice(Math.max(0, bad.index - 40), bad.index + 20))}`);
html = html.replace(main[0], () => `<script>${out.code}</script>`);

fs.writeFileSync(dst, html);
console.log(`${src} ${fs.statSync(src).size} → ${dst} ${Buffer.byteLength(html)} bytes`);
