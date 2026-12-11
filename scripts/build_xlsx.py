"""대시보드 원데이터를 엑셀 한 파일로 묶는다.
사용: python3 scripts/build_xlsx.py data office_market_data.xlsx
매주 자동 갱신 때 PPT와 함께 다시 만든다."""
import csv, json, os, sys, datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

DATA, OUT = sys.argv[1:3]
TEAL = '00BBAB'

# (시트 이름, 파일, [(열 키, 표시 이름)], 출처, 단위·설명)
SHEETS = [
    ('금리', 'kr_rates.json', [('month', '월'), ('base_rate', '기준금리(%)'), ('ktb_3y', '국고채 3년(%)'), ('ktb_10y', '국고채 10년(%)')], '한국은행 ECOS', '월평균, 기준금리는 월말'),
    ('환율·유가', 'fx_daily.json', [('date', '날짜'), ('usdkrw', '원/달러(원)'), ('wti', 'WTI 현물(달러/배럴)')], '한국은행 ECOS(환율), FRED(WTI)', '일별'),
    ('물가', 'kr_prices.json', [('month', '월'), ('cpi_yoy', '소비자물가 상승률(%)'), ('ppi_yoy', '생산자물가 상승률(%)')], '한국은행 ECOS', '전년동월비'),
    ('GDP', 'kr_gdp.json', [('quarter', '분기'), ('gdp_qoq', '전기비(%, 계절조정)'), ('gdp_yoy', '전년동기비(%)')], '한국은행 ECOS', '실질 GDP'),
    ('미국', 'us_macro.json', [('month', '월'), ('fed_funds', '기준금리(%)'), ('ust_10y', '국채 10년(%)'), ('cpi_yoy', 'CPI 상승률(%)'), ('core_pce_yoy', 'Core PCE 상승률(%)')], 'FRED (St. Louis Fed)', '월평균, 물가는 전년동월비'),
    ('BSI', 'kr_bsi.json', [('month', '월'), ('bsi_all', '전산업 업황 BSI'), ('bsi_nonmfg', '비제조업 업황 BSI')], '한국은행 ECOS', '100보다 낮으면 경기를 나쁘게 보는 기업이 더 많음'),
    ('착공·허가', 'kr_construction.json', [('month', '월'), ('starts_12m', '상업용 착공(만㎡, 최근 12개월)'), ('permits_12m', '상업용 허가(만㎡, 최근 12개월)')], '한국은행 ECOS', '전국, 업무시설 포함'),
    ('고용률', 'kr_employment.csv', [('month', '월'), ('seoul', '서울(%)'), ('gyeonggi', '경기(%)')], '통계청 KOSIS 경제활동인구조사', '15세 이상 고용률'),
    ('활동기업', 'active_firms.csv', [('year', '연도'), ('active_firms_k', '국내 활동기업 수(천 개)')], '통계청 KOSIS 기업생태계 행정통계', '연 1회'),
    ('공실률', 'office_vacancy.csv', [('quarter', '분기'), ('a_grade_cbre', '주요 권역 A급(%, CBRE)'), ('seoul_reb', '서울 전역(%, 부동산원)')], 'CBRE Research(수동 입력), 한국부동산원 R-ONE', '부동산원은 2026년 3분기부터 표본 개편'),
    ('권역별 현황', 'office_region.csv', [('region', '권역'), ('quarter', '분기'), ('vacancy', '공실률(%)'), ('rent_k_m2', '임대료(천 원/㎡·월)'), ('rent_k_py', '임대료(천 원/평·월)')], '한국부동산원 R-ONE', '최신 분기'),
    ('권역별 공실률 추이', 'office_region_trend.csv', [('quarter', '분기'), ('cbd', 'CBD(%)'), ('gbd', 'GBD(%)'), ('ybd', 'YBD 여의도·마포(%)'), ('cbd_new', 'CBD 개편 후(%)'), ('gbd_new', 'GBD 개편 후(%)'), ('ybd_new', 'YBD 개편 후 여의도(%)')], '한국부동산원 R-ONE', '2026년 3분기부터 표본·권역 개편'),
    ('실질임대료', 'office_rent.csv', None, 'CBRE Research(A급), 한국부동산원(권역 전체), 수동 입력', '천 원/평·월, 부동산원은 2026년 3분기부터 표본 개편'),
    ('거래규모', 'office_deals.csv', [('quarter', '분기'), ('office', '오피스(조 원)'), ('logistics', '물류(조 원)'), ('retail', '리테일(조 원)'), ('hotel', '호텔(조 원)')], '코람코자산신탁 R&S, 알스퀘어(수동 입력)', '상업용 부동산 거래규모'),
    ('공급 예정', 'office_supply.csv', [('year', '연도'), ('cbd', 'CBD(만㎡)'), ('gbd', 'GBD(만㎡)'), ('ybd', 'YBD(만㎡)')], 'Colliers Korea(수동 입력)', 'Grade A 신규 공급 예정'),
    ('공실률 전망', 'vacancy_outlook.csv', [('year', '연도(E는 전망)'), ('cbd', 'CBD 실적(%)'), ('cbd_base', 'CBD 전망(%)'), ('cbd_lo', 'CBD 오차 하단'), ('cbd_hi', 'CBD 오차 상단'), ('gbd', 'GBD 실적(%)'), ('gbd_base', 'GBD 전망(%)'), ('gbd_lo', 'GBD 오차 하단'), ('gbd_hi', 'GBD 오차 상단'), ('ybd', 'YBD 실적(%)'), ('ybd_base', 'YBD 전망(%)'), ('ybd_lo', 'YBD 오차 하단'), ('ybd_hi', 'YBD 오차 상단')], 'Newmark Research(수동 입력), 오차 범위는 부동산원 과거 변동으로 계산', ''),
    ('주간 코멘트', 'weekly_note.csv', [('date', '작성일'), ('no', '번호'), ('text', '내용')], '대시보드 자동 작성', ''),
]


def rows_of(fn):
    p = os.path.join(DATA, fn)
    if fn.endswith('.json'):
        d = json.load(open(p, encoding='utf-8'))
        return d['rows'] if isinstance(d, dict) else d
    return list(csv.DictReader(open(p, encoding='utf-8')))


def val(v):
    if v is None or v == '': return None
    if isinstance(v, (int, float)): return v
    try: return float(v) if any(c in v for c in '.eE') else int(v)
    except ValueError: return v


wb = Workbook()
guide = wb.active; guide.title = '안내'
today = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=9))).strftime('%Y-%m-%d')
guide['A1'] = '오피스 시장 대시보드 원데이터'; guide['A1'].font = Font(size=14, bold=True)
guide['A2'] = f'{today} 기준 · 매주 월요일 자동 갱신 · 경영지원본부 성장전략팀'
guide['A3'] = '민간 리서치(CBRE, Colliers, Newmark, 코람코, 알스퀘어 등) 수치의 저작권은 각 사에 있습니다.'
for c, h in zip('ABC', ('시트', '출처', '설명')):
    cell = guide[f'{c}5']; cell.value = h; cell.font = Font(bold=True, color='FFFFFF'); cell.fill = PatternFill('solid', fgColor=TEAL)
r = 6
for name, fn, cols, src, note in SHEETS:
    try:
        data = rows_of(fn)
    except FileNotFoundError:
        continue
    ws = wb.create_sheet(name)
    if cols is None:  # 실질임대료: 분기 × 구분 표로 편다
        segs = list(dict.fromkeys(x['segment'] for x in data))
        qs = sorted({x['quarter'] for x in data})
        m = {(x['quarter'], x['segment']): val(x['rent_k_per_pyeong']) for x in data}
        header = ['분기'] + segs
        body = [[q] + [m.get((q, s)) for s in segs] for q in qs]
    else:
        header = [h for _, h in cols]
        body = [[val(x.get(k)) for k, _ in cols] for x in data]
    ws.append(header)
    for row in body: ws.append(row)
    for j, h in enumerate(header, 1):
        cell = ws.cell(1, j); cell.font = Font(bold=True, color='FFFFFF'); cell.fill = PatternFill('solid', fgColor=TEAL)
        cell.alignment = Alignment(wrap_text=True, vertical='center')
        ws.column_dimensions[get_column_letter(j)].width = 60 if name == '주간 코멘트' and j == 3 else max(10, min(24, len(h) * 1.6))
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            if isinstance(cell.value, float): cell.number_format = '#,##0.00' if abs(cell.value) < 100 else '#,##0.0'
    ws.freeze_panes = 'B2'
    ws.row_dimensions[1].height = 32
    guide.cell(r, 1, name); guide.cell(r, 2, src); guide.cell(r, 3, note); r += 1
guide.column_dimensions['A'].width = 18; guide.column_dimensions['B'].width = 52; guide.column_dimensions['C'].width = 48
wb.save(OUT)
print('wrote', OUT, len(wb.sheetnames), 'sheets')
