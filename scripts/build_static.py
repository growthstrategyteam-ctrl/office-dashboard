"""대시보드 페이지(index.html 원본)와 데이터 파일을 묶어 로그인 없이 열리는 단독 HTML을 만든다.
사용법: python3 build_static.py <원본 index.html> <데이터 폴더> <출력 index.html>"""
import csv, json, os, re, sys, html, datetime
src, data_dir, out = sys.argv[1:4]
page = open(src, encoding='utf-8').read()
page = re.sub(r'<meta name="dash-[^"]*"[^>]*>\s*', '', page)

def typed(v):
    if v is None or v == '': return None
    return float(v) if re.fullmatch(r'-?\d+(\.\d+)?', v) else v

data = {}
for f in sorted(os.listdir(data_dir)):
    name, ext = os.path.splitext(f)
    p = os.path.join(data_dir, f)
    if ext == '.csv':
        with open(p, encoding='utf-8', newline='') as fh:
            data[name] = [{k: typed(v) for k, v in r.items()} for r in csv.DictReader(fh)]
    elif ext == '.json':
        d = json.load(open(p, encoding='utf-8'))
        data[name] = d['rows'] if isinstance(d, dict) and 'rows' in d else d

SOURCES = [
 ('한국은행 경제통계시스템(ECOS)', '기준금리, 국고채, 원/달러 환율, 소비자·생산자물가, GDP, 기업경기실사지수(BSI), 상업용 건축 착공·허가'),
 ('미국 세인트루이스 연준 FRED', '미국 기준금리·국채 10년·CPI·Core PCE, WTI 유가'),
 ('통계청 KOSIS', '서울·경기 고용률(경제활동인구조사), 국내 활동기업 수(기업생태계 행정통계)'),
 ('한국부동산원 R-ONE', '오피스 임대동향: 서울 및 권역별 공실률·임대료, 공실률 전망 범위 계산 (권역 전체 실질임대료는 CBRE 자료와 함께 재구성한 수동 입력)'),
 ('CBRE Research', '주요 권역 A급 공실률, 권역별 A급 실질임대료, 2026 공실률 전망 (수동 입력)'),
 ('Colliers Korea', '연도별 Grade A 공급 예정 (수동 입력)'),
 ('Newmark Research', '권역별 공실률 실적·전망 (수동 입력)'),
 ('코람코자산신탁 R&S, 알스퀘어', '상업용 부동산 거래규모 (수동 입력)'),
 ('Savills, 쿠시먼앤드웨이크필드, 알스퀘어, 젠스타메이트, NAI코리아, JLL', '하우스별 공실률 전망과 같은 하우스 실적 (공개 보도자료·기사 인용, 수동 입력)'),
]
built = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=9))).strftime('%Y.%m.%d %H:%M')
src_html = '<section class="oc-sec" id="sources"><h2><span>※</span>출처</h2><ul class="oc-assume" style="color:var(--oc-ink)">' + ''.join(
    f'<li><b>{html.escape(a)}</b>: {html.escape(b)}</li>' for a, b in SOURCES) + f'</ul><p class="oc-src" style="margin-top:8px">마지막 갱신: {built} (한국시간). 민간 리서치 수치의 저작권은 각 사에 있습니다.</p></section>'
page = page.replace('  <footer class="oc-foot">', src_html + '\n  <footer class="oc-foot">', 1)
page = page.replace('각 숫자의 출처와 받은 시점은 오른쪽 위 출처(Sources)에서 확인할 수 있습니다.', '각 숫자의 출처는 위 출처 목록에 있습니다.')

shim = r"""<script>
window.__DATA__ = %s;
window.dash = (() => {
  const calcs = {}, draws = {}, cache = {};
  const data = (n) => {
    if (n in window.__DATA__) return { status: 'ok', data: window.__DATA__[n] };
    if (calcs[n]) {
      if (!(n in cache)) { try { cache[n] = calcs[n].fn(...calcs[n].inputs.map((i) => window.__DATA__[i] || [])); } catch (e) { console.error(n, e); cache[n] = null; } }
      return cache[n] ? { status: 'ok', data: cache[n] } : { status: 'error' };
    }
    return { status: 'missing' };
  };
  const run = () => { for (const [n, fns] of Object.entries(draws)) for (const el of document.querySelectorAll(`[data-draw="${n}"]`)) for (const f of fns) { try { f(el); } catch (e) { console.error(n, e); } } };
  let t; addEventListener('resize', () => { clearTimeout(t); t = setTimeout(run, 150); });
  addEventListener('DOMContentLoaded', run);
  return { calc: (n, c) => { calcs[n] = c; }, draw: (n, f) => { (draws[n] = draws[n] || []).push(f); }, data };
})();
</script>""" % json.dumps(data, ensure_ascii=False, separators=(',', ':'))

head = """<!DOCTYPE html>
<html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>오피스 시장 대시보드</title>
<link rel="icon" href="data:image/svg+xml,<svg xmlns=%22http://www.w3.org/2000/svg%22 viewBox=%220 0 100 100%22><text y=%22.9em%22 font-size=%2290%22>🏢</text></svg>">
<link rel="stylesheet" href="https://cdn.jsdelivr.net/gh/orioncactus/pretendard@v1.3.9/dist/web/static/pretendard.min.css">
<script>""" + open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'd3.min.js'), encoding='utf-8').read() + """</script>
<style>
:root{--color-fg:#161819;--color-fg-muted:#5f6568;--color-border-line:#dfe3e6;--color-panel:#fff;--color-bg:#fff;--font-anthropic-sans:system-ui}
@media (prefers-color-scheme:dark){:root{--color-fg:#eceeef;--color-fg-muted:#a3a9ad;--color-border-line:#34393c;--color-panel:#1b1e20;--color-bg:#141618}}
body{margin:0;background:var(--color-bg)}
.oc{max-width:1200px;margin:0 auto;padding:28px 20px 40px}
</style>
""" + shim + "\n</head><body>\n"
open(out, 'w', encoding='utf-8').write(head + page + "\n</body></html>\n")
print('wrote', out, len(data), 'datasets')
