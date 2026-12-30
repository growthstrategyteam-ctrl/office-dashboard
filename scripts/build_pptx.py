"""대시보드 지표를 sara님 보고서(오피스 시장 현황 및 전망) 양식의 PPT로 만든다.

사용법: python3 build_pptx.py <data 폴더> <양식 pptx> <출력 pptx>
- 양식 pptx 의 표지(1번 슬라이드)와 마스터·글꼴을 그대로 쓰고, 나머지 슬라이드는 지운 뒤 새로 그린다.
- 차트는 모두 PowerPoint 기본 차트라 열어서 데이터 편집이 가능하다.
- 숫자는 data 폴더의 최신 파일에서만 가져온다. 문장도 그 숫자로 만든다(해석은 주간 코멘트만).
"""
import csv, json, os, sys, datetime
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_TICK_MARK, XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION, XL_TICK_LABEL_POSITION
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.dml import MSO_LINE_DASH_STYLE

DATA, TEMPLATE, OUT = sys.argv[1:4]
FONT = 'Noto Sans KR'
TEAL, INK, MUTE, GREY, BLUE, ORANGE = '00BBAB', '161819', '646D70', '9AA1A6', '3D63F0', 'FF9F1C'
LIGHT = 'E3E6E8'
KST = datetime.timezone(datetime.timedelta(hours=9))
TODAY = datetime.datetime.now(KST)


def rgb(h): return RGBColor.from_string(h)


def load(name):
    p = os.path.join(DATA, name)
    if name.endswith('.json'):
        d = json.load(open(p, encoding='utf-8'))
        return d['rows'] if isinstance(d, dict) and 'rows' in d else d
    with open(p, encoding='utf-8', newline='') as f:
        return list(csv.DictReader(f))


def num(v):
    if v is None or v == '': return None
    try: return float(v)
    except ValueError: return None


def last(rows, key):
    for r in reversed(rows):
        if num(r.get(key)) is not None: return r
    return None


def qlbl(q):  # 2026Q3 -> '26 3Q
    return f"'{q[2:4]} {q[5]}Q" if len(q) == 6 and q[4] == 'Q' else q


def mlbl(m):  # 2026-11 -> 26.11
    return f"{m[2:4]}.{m[5:7]}" if len(m) >= 7 else m


def f1(v): return '–' if v is None else f'{v:,.1f}'
def f2(v): return '–' if v is None else f'{v:,.2f}'
def sgn(v, unit='%p', d=1): return '–' if v is None else f"{'+' if v > 0 else ''}{v:.{d}f}{unit}"


# ---------- 데이터 ----------
rates, fx, prices, gdp = load('kr_rates.json'), load('fx_daily.json'), load('kr_prices.json'), load('kr_gdp.json')
us, bsi, cons, emp = load('us_macro.json'), load('kr_bsi.json'), load('kr_construction.json'), load('kr_employment.csv')
vac, rent, deals, supply = load('office_vacancy.csv'), load('office_rent.csv'), load('office_deals.csv'), load('office_supply.csv')
region, rtrend, outlook, firms = load('office_region.csv'), load('office_region_trend.csv'), load('vacancy_outlook.csv'), load('active_firms.csv')
note = load('weekly_note.csv')

# 시장 국면 신호: 대시보드 dash.calc('phase') 와 같은 규칙
def phase():
    out = []
    def sig(v, lo, hi, low_landlord=True):
        if v is None: return 'neutral'
        if v <= lo: return 'landlord' if low_landlord else 'tenant'
        if v >= hi: return 'tenant' if low_landlord else 'landlord'
        return 'neutral'
    va = [r for r in vac if num(r['a_grade_cbre']) is not None]
    if va:
        a = va[-1]; av = num(a['a_grade_cbre'])
        out.append(('A급 공실률 수준', f"{av:.1f}% ({qlbl(a['quarter'])})", '5% 이하 임대인 · 10% 초과 임차인', sig(av, 5, 10.0001)))
        prev = next((r for r in va if r['quarter'] == f"{int(a['quarter'][:4]) - 1}{a['quarter'][4:]}"), None)
        if prev:
            d = round(av - num(prev['a_grade_cbre']), 1)
            out.append(('A급 공실률 1년 변화', sgn(d), '-0.5%p 이하 임대인 · +0.5%p 이상 임차인', sig(d, -0.5, 0.5)))
    vs = last(vac, 'seoul_reb')
    if vs:
        v = num(vs['seoul_reb']); out.append(('서울 전역 공실률', f"{v:.1f}% ({qlbl(vs['quarter'])})", '5% 이하 임대인 · 8% 초과 임차인', sig(v, 5, 8.0001)))
    segs = sorted({r['segment'] for r in rent if r['segment'].endswith('A급')})
    g = []
    for s in segs:
        rr = [r for r in rent if r['segment'] == s and num(r['rent_k_per_pyeong']) is not None]
        if not rr: continue
        l = rr[-1]; p = next((r for r in rr if r['quarter'] == f"{int(l['quarter'][:4]) - 1}{l['quarter'][4:]}"), None)
        if p: g.append((num(l['rent_k_per_pyeong']) / num(p['rent_k_per_pyeong']) - 1) * 100)
    if g:
        v = sum(g) / len(g); out.append(('A급 임대료 1년 상승률', sgn(v, '%'), '3% 이상 임대인 · 0% 이하 임차인', sig(v, 0, 3, False)))
    rk = [r for r in rates if num(r['ktb_10y']) is not None]
    if len(rk) > 6:
        d = round(num(rk[-1]['ktb_10y']) - num(rk[-7]['ktb_10y']), 2)
        out.append(('국고채 10년 6개월 변화', sgn(d, '%p', 2), '-0.25%p 이하 임대인 · +0.25%p 이상 임차인', sig(d, -0.25, 0.25)))
    tot = [(int(r['year']), sum(num(r[k]) or 0 for k in ('cbd', 'gbd', 'ybd'))) for r in supply]
    if len(tot) >= 4:
        avg = sum(v for _, v in tot) / len(tot)
        n2 = (tot[0][1] + tot[1][1]) / 2; n4 = (tot[2][1] + tot[3][1]) / 2
        out.append((f'신규 공급 {tot[0][0]}~{tot[1][0]}년', f'연 {n2:.0f}만㎡ (평균의 {n2 / avg:.1f}배)', '연평균의 0.8배 이하 임대인 · 1.2배 이상 임차인', sig(n2 / avg, 0.8, 1.2)))
        out.append((f'신규 공급 {tot[2][0]}~{tot[3][0]}년 (선행)', f'연 {n4:.0f}만㎡ (평균의 {n4 / avg:.1f}배)', '같은 기준, 3~4년 뒤를 미리 보는 신호', sig(n4 / avg, 0.8, 1.2)))
    sc = sum(1 if s == 'landlord' else -1 if s == 'tenant' else 0 for *_, s in out)
    verdict = 'landlord' if sc >= 2 else 'tenant' if sc <= -2 else 'neutral'
    return out, verdict

SIG = {'landlord': '임대인 우위', 'neutral': '균형', 'tenant': '임차인 우위'}
SIGC = {'landlord': 'E07A00', 'neutral': GREY, 'tenant': BLUE}

# 하우스별 전망: 대시보드 HOUSE_FC 와 같은 내용(수동)
HOUSE_FC = [
    ('Newmark', '보고서 인용', '2026년', '–', '8.0', '2.2', '3.7'),
    ('Newmark', '보고서 인용', '2027년', '–', '8.4', '2.4', '3.4'),
    ('Newmark', '보고서 인용', '2028년', '–', '10.5', '3.0', '4.4'),
    ('Savills', '2026.04', '2026년', '5~7', '8~10', '2~3', '3~5'),
    ('Savills', '2026.11', '단기', '–', '약 9', '5 미만', '안정'),
    ('CBRE', '2026.01', '2026년', '소폭 상승, 5 미만', '–', '–', '–'),
    ('알스퀘어', '2025.12', '~2031년', '–', '상승, 두 자릿수 가능', '약 6', '3대'),
    ('젠스타메이트', '2025.01', '2026년 말 / 2029년', '8.7 / 14 이상', '–', '–', '–'),
]


def house_from_dashboard():
    """대시보드 원문의 HOUSE_FC 를 읽어 두 곳이 어긋나지 않게 한다. 못 읽으면 위 목록을 쓴다"""
    import re
    src = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'dashboard_source.html')
    try:
        t = open(src, encoding='utf-8').read()
        body = t[t.index('const HOUSE_FC = ['):]; body = body[:body.index('];')]
        rows = []
        for m in re.finditer(r"\{([^}]*)\}", body):
            f = dict(re.findall(r"(\w+):\s*'((?:[^'\\]|\\.)*)'", m.group(1)))
            rows.append(tuple(f.get(k, '') or '–' for k in ('h', 'd', 't', 's', 'cbd', 'gbd', 'ybd')))
        return rows or None
    except Exception:
        return None


HOUSE_FC = house_from_dashboard() or HOUSE_FC


def _dash_src():
    try:
        return open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'dashboard_source.html'), encoding='utf-8').read()
    except Exception:
        return ''


def hits_from_dashboard():
    """대시보드 HOUSE_HIT(과거 전망과 실제)를 읽는다. 못 읽으면 빈 목록"""
    import re
    t = _dash_src()
    try:
        body = t[t.index('const HOUSE_HIT = ['):]; body = body[:body.index('];')]
    except ValueError:
        return []
    out = []
    for m in re.finditer(r"\{([^}]*)\}", body):
        f = {}
        for k, v in re.findall(r"(\w+):\s*('(?:[^'\\]|\\.)*'|\"(?:[^\"\\]|\\.)*\"|-?[\d.]+)", m.group(1)):
            f[k] = v[1:-1] if v[0] in '\'"' else float(v)
        out.append(f)
    return out


def hit_err(r):
    """실제 − 전망. 범위 전망은 범위 끝까지의 거리, 범위 안이면 0 (대시보드 hitErr 와 같은 규칙)"""
    a = r['a']
    if r.get('f') is not None: e = a - r['f']
    elif r.get('lo') is not None and a < r['lo']: e = a - r['lo']
    elif r.get('hi') is not None and a > r['hi']: e = a - r['hi']
    else: e = 0
    return round(e, 1)


def seoul_map():
    """대시보드의 서울 25개 구 윤곽(SEOUL)을 읽는다"""
    t = _dash_src()
    try:
        i = t.index('const SEOUL = ') + len('const SEOUL = '); j = t.index(';\n', i)
        return json.loads(t[i:j])
    except (ValueError, json.JSONDecodeError):
        return None


HOUSE_HIT = hits_from_dashboard()
SEOUL = seoul_map()
MAPR = [('CBD', 'CBD 도심', ('중구', '종로구'), TEAL, (300, 222), (300, 150)),
        ('GBD', 'GBD 강남', ('강남구', '서초구'), BLUE, (392, 372), (470, 300)),
        ('YBD', 'YBD 여의도', ('영등포구',), ORANGE, (204, 316), (95, 445))]

# ---------- 양식 ----------
prs = Presentation(TEMPLATE)
sld = prs.slides._sldIdLst
for sid in list(sld)[1:]:  # 표지만 남기고 지운다
    prs.part.drop_rel(sid.rId); sld.remove(sid)
BLANK = next(l for l in prs.slide_layouts if l.name == 'BLANK')

cover = prs.slides[0]
for sh in cover.shapes:
    if not sh.has_text_frame: continue
    t = sh.text_frame.text
    paras = sh.text_frame.paragraphs
    if '현황' in t:
        lines = ['오피스 시장 대시보드', '주간 지표 리포트']
    elif '성장전략팀' in t:
        lines = [f'{TODAY.year}년 {TODAY.month}월 {TODAY.day}일 기준', '경영지원본부 성장전략팀']
    else:
        continue
    for p, txt in zip(paras, lines):
        if p.runs:
            p.runs[0].text = txt
            for r in p.runs[1:]: r.text = ''


def text(slide, x, y, w, h, s, size=10, bold=False, color=INK, align=None, anchor=None, wrap=True):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = wrap
    tf.margin_left = tf.margin_right = Inches(0.04); tf.margin_top = tf.margin_bottom = Inches(0.02)
    if anchor: tf.vertical_anchor = anchor
    lines = s if isinstance(s, list) else [s]
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if align: p.alignment = align
        r = p.add_run(); r.text = ln
        f = r.font; f.name = FONT; f.size = Pt(size); f.bold = bold; f.color.rgb = rgb(color)
    return tb


def bullets(slide, x, y, w, h, items, size=10):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = True
    for i, it in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        r = p.add_run(); r.text = f'• {it}'
        r.font.name = FONT; r.font.size = Pt(size); r.font.color.rgb = rgb(INK)
        p.space_after = Pt(2)
    return tb


def tab(slide, x, y, w, label):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(0.27))
    s.fill.solid(); s.fill.fore_color.rgb = rgb(TEAL); s.line.fill.background(); s.shadow.inherit = False
    tf = s.text_frame; tf.margin_left = Inches(0.08); tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.LEFT
    r = p.add_run(); r.text = label; r.font.name = FONT; r.font.size = Pt(11); r.font.bold = True; r.font.color.rgb = rgb('FFFFFF')


def page(section, title, headline, body):
    s = prs.slides.add_slide(BLANK)
    text(s, 0.49, 0.34, 9.0, 0.24, section, 12, True, MUTE)
    text(s, 0.49, 0.62, 9.0, 0.34, title, 15, True, INK)
    text(s, 0.49, 1.0, 9.0, 0.26, headline, 12, True, INK)
    if body: bullets(s, 0.45, 1.28, 9.1, 0.62, body, 9.5)
    return s


def source(s, x, txt):
    text(s, x, 5.3, 4.6, 0.2, f'※ 출처: {txt}', 6, False, MUTE)


def style_axis(ax, size=8, fmt=None):
    ax.has_major_gridlines = False
    ax.format.line.fill.background()
    ax.tick_labels.font.size = Pt(size); ax.tick_labels.font.name = FONT; ax.tick_labels.font.color.rgb = rgb(MUTE)
    if fmt: ax.tick_labels.number_format = fmt; ax.tick_labels.number_format_is_linked = False


def to_dates(cats):
    """긴 시계열 축을 날짜 축으로 바꾼다. 반환: (날짜 목록, 기본 단위, 주 눈금 개월 수) 또는 None.
    월(26.11)·분기('26 3Q)·일(date) 레이블을 날짜로 바꿔 PowerPoint 가 26.01 처럼 월 단위 레이블을 일정 간격으로 그리게 한다."""
    import re
    if cats and all(isinstance(c, datetime.date) for c in cats):
        span = (cats[-1] - cats[0]).days / 30.4
        return list(cats), 'days', 6 if span <= 36 else 12
    if len(cats) <= 16: return None
    ms = [re.match(r"^(\d{2})\.(\d{2})$", str(c)) for c in cats]
    if all(ms):
        return [datetime.date(2000 + int(m.group(1)), int(m.group(2)), 1) for m in ms], 'months', 12
    qs = [re.match(r"^'(\d{2}) ?(\d)Q$", str(c)) for c in cats]
    if all(qs):
        return [datetime.date(2000 + int(m.group(1)), 3 * int(m.group(2)) - 2, 1) for m in qs], 'months', 12
    return None


def date_axis(c, base, major):
    """dateAx 에 기본 단위와 주 눈금 간격(개월)을 넣는다"""
    from pptx.oxml.ns import qn
    from lxml import etree
    ax = c._chartSpace.find('.//' + qn('c:dateAx'))
    if ax is None: return
    for tag in ('c:baseTimeUnit', 'c:majorUnit', 'c:majorTimeUnit', 'c:minorUnit', 'c:minorTimeUnit'):
        for old in ax.findall(qn(tag)): ax.remove(old)
    vals = (('c:baseTimeUnit', base), ('c:majorUnit', str(major)), ('c:majorTimeUnit', 'months'))
    anchor = ax.find(qn('c:extLst'))
    for tag, v in vals:
        el = etree.Element(qn(tag)); el.set('val', v)
        if anchor is not None: anchor.addprevious(el)
        else: ax.append(el)
    bp = ax.find(qn('c:txPr') + '/' + qn('a:bodyPr'))
    if bp is not None: bp.set('rot', '0'); bp.set('vert', 'horz'); bp.set('wrap', 'none')


def year_groups(cats):
    """긴 월별·주별·분기별 축이면 점마다 연도를 돌려준다(아니면 None). 축을 연도 묶음 2단으로 그려 레이블이 겹치지 않게 한다"""
    import re
    return None  # 2단 연도 축은 쓰지 않는다: 월(26.11)·분기('26 3Q) 한 줄 레이블을 몇 칸마다 보여 준다
    if len(cats) <= 16: return None
    for pat in (r"^(\d{2})\.\d{2}$", r"^'(\d{2}) ?\dQ$"):
        ms = [re.match(pat, str(c)) for c in cats]
        if all(ms): return ["'" + m.group(1) for m in ms]
    return None


def set_categories(cd, cats):
    ys = year_groups(cats)
    if ys is None:
        cd.categories = cats; return False
    groups = []
    for y in ys:
        if groups and groups[-1][0] == y: groups[-1][1] += 1
        else: groups.append([y, 1])
    full = max(g[1] for g in groups)
    for y, k in groups:  # 몇 점뿐인 첫·끝 연도는 레이블을 비워 겹침을 막는다
        parent = cd.add_category(y if k >= full / 3 else ' ')
        for _ in range(k): parent.add_sub_category(' ')
    return True


def divider(slide, c, x, y, w, h, n, idx, label):
    """선 차트에서 idx번째 분기부터 기준이 바뀐 구간을 음영과 세로 점선으로 표시한다.
    그림 영역 위치를 고정(manualLayout)해 두어야 도형 위치가 차트와 맞는다"""
    from pptx.oxml.ns import qn
    from lxml import etree
    PX, PY, PW, PH = 0.11, 0.27, 0.85, 0.60
    pa = c._chartSpace.find('.//' + qn('c:plotArea'))
    old = pa.find(qn('c:layout'))
    if old is not None: pa.remove(old)
    lay = etree.SubElement(pa, qn('c:layout')); pa.remove(lay); pa.insert(0, lay)
    ml = etree.SubElement(lay, qn('c:manualLayout'))
    for tag, val in (('c:layoutTarget', 'inner'), ('c:xMode', 'edge'), ('c:yMode', 'edge'), ('c:x', PX), ('c:y', PY), ('c:w', PW), ('c:h', PH)):
        etree.SubElement(ml, qn(tag)).set('val', str(val))
    va = c._chartSpace.find('.//' + qn('c:valAx'))  # 점이 각 칸 가운데 오도록 고정(프로그램마다 기본값이 다름)
    if va.find(qn('c:crossBetween')) is None:
        cb = etree.Element(qn('c:crossBetween')); cb.set('val', 'between')
        anchor = va.find(qn('c:crosses'))
        if anchor is None: anchor = va.find(qn('c:crossesAt'))
        anchor.addnext(cb)
    xd = x + w * (PX + PW * idx / n); x1 = x + w * (PX + PW); y0 = y + h * PY; hh = h * PH
    r = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(xd), Inches(y0), Inches(x1 - xd), Inches(hh))
    r.fill.solid(); r.fill.fore_color.rgb = rgb(GREY); r.line.fill.background(); r.shadow.inherit = False
    sf = r.fill._xPr.find(qn('a:solidFill'))[0]; etree.SubElement(sf, qn('a:alpha')).set('val', '15000')
    ln = slide.shapes.add_connector(1, Inches(xd), Inches(y0), Inches(xd), Inches(y0 + hh))
    ln.line.color.rgb = rgb(MUTE); ln.line.width = Pt(0.75); ln.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    text(slide, xd - 1.6, y0 - 0.17, 1.56, 0.16, label, 7, False, MUTE, align=PP_ALIGN.RIGHT)


def chart(slide, x, y, w, h, kind, cats, series, unit=None, fmt='0.0', label_every=None, legend=True, gap=None, overlap=None, skip=None, dash_pos=None, end_pos=None):
    """series: [(이름, 값 목록, 색, 굵기, 점선여부)]"""
    cd = CategoryChartData(); dt = to_dates(cats)
    if dt:
        cd.categories = dt[0]; cd.categories.number_format = 'yy.mm'; multi = False
    else:
        multi = set_categories(cd, cats)
    for nm, vals, *_ in series: cd.add_series(nm, vals)
    gf = slide.shapes.add_chart(kind, Inches(x), Inches(y), Inches(w), Inches(h), cd)
    c = gf.chart
    c.font.name = FONT; c.font.size = Pt(8); c.has_title = False
    c.has_legend = legend  # 계열이 하나여도 범례 줄을 두어 단위 표기와 축 숫자가 겹치지 않게 한다
    if c.has_legend:
        c.legend.position = XL_LEGEND_POSITION.TOP; c.legend.include_in_layout = False
        c.legend.font.size = Pt(8); c.legend.font.name = FONT
    va, ca = c.value_axis, c.category_axis
    style_axis(va, fmt=fmt); va.has_major_gridlines = True
    va.major_gridlines.format.line.color.rgb = rgb(LIGHT); va.major_gridlines.format.line.width = Pt(0.5)
    style_axis(ca); ca.format.line.color.rgb = rgb(LIGHT)
    ca.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    if multi: ca.major_tick_mark = XL_TICK_MARK.NONE
    if dt:
        ca.tick_labels.number_format = 'yy.mm'; ca.tick_labels.number_format_is_linked = False
        ca.major_tick_mark = XL_TICK_MARK.OUTSIDE
        date_axis(c, dt[1], dt[2])
    else:
        cat_skip(c, 1 if multi else (skip or max(1, -(-len(cats) // 9))))
    plot = c.plots[0]
    if gap is not None: plot.gap_width = gap
    if dt and kind in (XL_CHART_TYPE.COLUMN_CLUSTERED, XL_CHART_TYPE.COLUMN_STACKED): plot.gap_width = 0  # 날짜 축 막대는 한 달 폭이라 간격 없이
    if overlap is not None: plot.overlap = overlap
    n = len(cats)
    step = label_every or max(1, -(-n // 8))
    for (nm, vals, color, width, dash), ser in zip(series, plot.series):
        line_kind = kind in (XL_CHART_TYPE.LINE, XL_CHART_TYPE.LINE_MARKERS)
        if line_kind:
            ser.format.line.color.rgb = rgb(color); ser.format.line.width = Pt(width)
            if dash: ser.format.line.dash_style = MSO_LINE_DASH_STYLE.DASH
            ser.smooth = False
            from pptx.enum.chart import XL_MARKER_STYLE
            ser.marker.style = XL_MARKER_STYLE.NONE
            if sum(v is not None for v in vals) == 1:  # 점 하나뿐인 계열(개편 후 첫 분기)은 점을 보이게
                ser.marker.style = XL_MARKER_STYLE.CIRCLE; ser.marker.size = 5
                ser.marker.format.fill.solid(); ser.marker.format.fill.fore_color.rgb = rgb(color)
                ser.marker.format.line.color.rgb = rgb(color)
        else:
            ser.format.fill.solid(); ser.format.fill.fore_color.rgb = rgb(color)
        # 레이블: 끝에서부터 step 간격, 마지막 값은 굵게
        idx = [] if label_every == 0 else [i for i in range(n - 1, -1, -step)]
        k = [x[0] for x in series].index(nm)
        if line_kind and len(series) >= 3 and k > 0:  # 계열이 많으면 첫 계열만 중간 값, 나머지는 끝 값만
            idx = [] if '오차' in nm else [max((i for i in range(n) if vals[i] is not None), default=n - 1)]
        if end_pos == 'dash_only' and line_kind and not dash:  # 실선 끝 값은 본문에 있으니 생략(점선 끝 값과 겹침 방지)
            last = max((j for j in range(n) if vals[j] is not None), default=-1)
            idx = [i for i in idx if i != last]
        for i in idx:
            if vals[i] is None or (vals[i] == 0 and not line_kind): continue
            dl = ser.points[i].data_label
            dl.has_text_frame = True
            dl.text_frame.text = (fmt and format_value(vals[i], fmt))
            run = dl.text_frame.paragraphs[0].runs[0]
            run.font.size = Pt(8 if i == n - 1 else 7); run.font.bold = i == n - 1; run.font.color.rgb = rgb(color if line_kind else INK)
            run.font.name = FONT
            singles = [j for j, x in enumerate(series) if sum(v is not None for v in x[1]) == 1]
            if line_kind and k in singles:  # 점 하나짜리 계열이 겹치지 않게 위·아래를 번갈아
                pos = XL_LABEL_POSITION.ABOVE if singles.index(k) % 2 == 0 else XL_LABEL_POSITION.BELOW
            else:
                pos = None
            dl.position = pos or ((dash_pos or XL_LABEL_POSITION.RIGHT) if dash else XL_LABEL_POSITION.ABOVE) if line_kind else (XL_LABEL_POSITION.CENTER if kind == XL_CHART_TYPE.COLUMN_STACKED else XL_LABEL_POSITION.OUTSIDE_END)
    if unit: text(slide, x, y - 0.02, 1.6, 0.16, f'({unit})', 8, False, '7C7C7C')
    return c


def cat_skip(c, k):
    """가로축 눈금 레이블을 k개마다 하나씩, 눕히지 않고 표시"""
    from pptx.oxml.ns import qn
    from lxml import etree
    ax = c._chartSpace.find('.//' + qn('c:catAx'))
    if ax is None: return
    for tag in ('c:tickLblSkip', 'c:tickMarkSkip'):
        old = ax.find(qn(tag))
        if old is not None: ax.remove(old)
    nm = ax.find(qn('c:noMultiLvlLbl'))
    for tag in ('c:tickLblSkip', 'c:tickMarkSkip'):
        el = etree.SubElement(ax, qn(tag)); el.set('val', str(k))
        if nm is not None: nm.addprevious(el)
    bp = ax.find(qn('c:txPr') + '/' + qn('a:bodyPr'))
    if bp is not None: bp.set('rot', '0'); bp.set('vert', 'horz'); bp.set('wrap', 'none')


def format_value(v, fmt):
    if fmt == '#,##0': return f'{v:,.0f}'
    if fmt == '0.00': return f'{v:.2f}'
    return f'{v:,.1f}'


def table(slide, x, y, w, rows, widths, size=8, head_fill=TEAL, colors=None):
    shp = slide.shapes.add_table(len(rows), len(rows[0]), Inches(x), Inches(y), Inches(w), Inches(0.24 * len(rows)))
    tb = shp.table
    for j, cw in enumerate(widths): tb.columns[j].width = Inches(cw)
    for i, row in enumerate(rows):
        tb.rows[i].height = Inches(0.22)
        for j, val in enumerate(row):
            cell = tb.cell(i, j); cell.margin_left = cell.margin_right = Inches(0.04); cell.margin_top = cell.margin_bottom = Inches(0.01)
            cell.fill.solid(); cell.fill.fore_color.rgb = rgb(head_fill if i == 0 else ('FFFFFF' if i % 2 else 'F4F6F7'))
            tf = cell.text_frame; tf.word_wrap = True; tf.text = ''
            r = tf.paragraphs[0].add_run(); r.text = str(val)
            r.font.name = FONT; r.font.size = Pt(size); r.font.bold = i == 0
            r.font.color.rgb = rgb('FFFFFF' if i == 0 else (colors.get((i, j), INK) if colors else INK))
    return tb


def series_of(rows, key, since=None, xkey='month'):
    rr = [r for r in rows if since is None or r[xkey] >= since]
    return [r[xkey] for r in rr], [num(r.get(key)) for r in rr]


L, R, CY, CW, CH = 0.44, 5.09, 2.39, 4.54, 2.85
LINE = XL_CHART_TYPE.LINE

# 주간 메일(build_email.py)이 같은 숫자를 쓰도록 요약을 함께 남긴다
def _summary():
    rows, verdict = phase()
    fxr = [r for r in fx if num(r['usdkrw']) is not None]; fl = fxr[-1]
    import datetime as _dt
    wk = (_dt.date.fromisoformat(fl['date']) - _dt.timedelta(days=7)).isoformat()
    fp = next((r for r in reversed(fxr) if r['date'] <= wk), None)
    lv = lambda rows_, k: last(rows_, k)
    b, k10, pc, bs, el, cl = lv(rates, 'base_rate'), lv(rates, 'ktb_10y'), lv(prices, 'cpi_yoy'), lv(bsi, 'bsi_all'), lv(emp, 'seoul'), lv(cons, 'starts_12m')
    va, vs = lv(vac, 'a_grade_cbre'), lv(vac, 'seoul_reb')
    rq = sorted({r['quarter'] for r in rent if r['segment'].endswith('A급')})
    arent = {r['segment'][:3]: num(r['rent_k_per_pyeong']) for r in rent if rq and r['quarter'] == rq[-1] and r['segment'].endswith('A급')}
    return {
        'asof': datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=9))).strftime('%Y-%m-%d'),
        'verdict': verdict, 'counts': {k: sum(1 for *_, x in rows if x == k) for k in ('landlord', 'neutral', 'tenant')},
        'phase': [{'name': a, 'value': b_, 'rule': c, 'signal': d} for a, b_, c, d in rows],
        'kpi': [
            {'label': '기준금리', 'value': f"{num(b['base_rate']):.2f}%", 'note': mlbl(b['month'])},
            {'label': '국고채 10년', 'value': f"{num(k10['ktb_10y']):.2f}%", 'note': f"{mlbl(k10['month'])} 평균"},
            {'label': '원/달러', 'value': f"{num(fl['usdkrw']):,.1f}원", 'note': f"{fl['date'][5:].replace('-', '/')} · 전주 대비 {sgn(num(fl['usdkrw']) - num(fp['usdkrw']), '원') if fp else '–'}"},
            {'label': '소비자물가', 'value': f"{num(pc['cpi_yoy']):.1f}%", 'note': mlbl(pc['month'])},
            {'label': '전산업 BSI', 'value': f"{num(bs['bsi_all']):.0f}", 'note': mlbl(bs['month'])},
            {'label': '서울 고용률', 'value': f"{num(el['seoul']):.1f}%", 'note': mlbl(el['month'])},
            {'label': '상업용 착공', 'value': f"{num(cl['starts_12m']):,.0f}만㎡", 'note': f"{mlbl(cl['month'])} · 최근 12개월"},
            {'label': 'A급 공실률', 'value': f"{num(va['a_grade_cbre']):.1f}%", 'note': f"{qlbl(va['quarter'])} · CBRE"},
            {'label': '서울 전역 공실률', 'value': f"{num(vs['seoul_reb']):.1f}%", 'note': f"{qlbl(vs['quarter'])} · 부동산원"},
        ],
        'region': [{'region': r['region'], 'quarter': r['quarter'], 'vacancy': num(r['vacancy']), 'rent_py': num(r['rent_k_py']), 'a_rent': arent.get(str(r['region'])[:3])} for r in region],
        'a_rent_quarter': rq[-1] if rq else None,
        'note': [r['text'] for r in note],
    }

# ---------- 00 핵심 지표 ----------
SUMMARY = _summary()
s = page('00 이번 주 시장 읽기', '핵심 지표 한눈에', f"시장 국면 {SIG[SUMMARY['verdict']]} · 대시보드 맨 위 핵심 지표 9개", None)
for n_, k_ in enumerate(SUMMARY['kpi']):
    cx, cy = L + (n_ % 3) * 3.08, 1.45 + (n_ // 3) * 1.25
    box = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(cx), Inches(cy), Inches(2.94), Inches(1.1))
    box.fill.solid(); box.fill.fore_color.rgb = rgb('FFFFFF'); box.line.color.rgb = rgb(LIGHT); box.line.width = Pt(0.75); box.shadow.inherit = False
    bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(cx), Inches(cy), Inches(2.94), Inches(0.05))
    manual = k_['label'] in ('A급 공실률',)
    bar.fill.solid(); bar.fill.fore_color.rgb = rgb(GREY if manual else TEAL); bar.line.fill.background(); bar.shadow.inherit = False
    text(s, cx + 0.1, cy + 0.12, 2.75, 0.24, k_['label'], 10, True, MUTE)
    text(s, cx + 0.1, cy + 0.36, 2.75, 0.42, k_['value'], 22, True, INK)
    text(s, cx + 0.1, cy + 0.8, 2.75, 0.22, k_['note'], 8.5, False, MUTE)
source(s, L, '대시보드 핵심 지표(청록 막대는 매주 자동, 회색 막대는 민간 리포트 수동 입력)')

# ---------- 00 시장 읽기 ----------
sigs, verdict = phase()
cnt = {k: sum(1 for *_, s in sigs if s == k) for k in SIG}
s = page('00 이번 주 시장 읽기', '주간 시장 코멘트와 시장 국면',
         f"시장 국면 판정: {SIG[verdict]} (임대인 우위 {cnt['landlord']} · 균형 {cnt['neutral']} · 임차인 우위 {cnt['tenant']})", None)
tab(s, L, 1.4, CW, f"주간 시장 코멘트 ({note[0]['date'].replace('-', '.')} 작성)" if note else '주간 시장 코멘트')
bullets(s, L, 1.75, CW, 3.4, [r['text'] for r in note], 10)
tab(s, R, 1.4, CW, '시장 국면 신호등')
rows = [('지표', '현재', '판정', '기준')] + [(a, b, SIG[d], c) for a, b, c, d in sigs]
colors = {(i + 1, 2): SIGC[d] for i, (*_, d) in enumerate(sigs)}
table(s, R, 1.75, CW, rows, [1.25, 1.05, 0.7, 1.54], 7, colors=colors)
source(s, L, '대시보드 자동 판정. 임대인 우위 신호 수 − 임차인 우위 신호 수가 2 이상이면 임대인 우위, -2 이하면 임차인 우위')

# ---------- 01 거시 경제 ----------
b, k3, k10 = last(rates, 'base_rate'), last(rates, 'ktb_3y'), last(rates, 'ktb_10y')
rk = [r for r in rates if num(r['ktb_10y']) is not None]
d6 = num(rk[-1]['ktb_10y']) - num(rk[-7]['ktb_10y'])
fxr = [r for r in fx if num(r['usdkrw']) is not None]
fxl = fxr[-1]; fxy = next((r for r in fxr if r['date'] >= f"{int(fxl['date'][:4]) - 1}{fxl['date'][4:]}"), fxr[0])
s = page('01 거시 경제', '1. 금리와 환율',
         f"기준금리 {num(b['base_rate']):.2f}%, 국고채 10년 {num(k10['ktb_10y']):.2f}%({mlbl(k10['month'])} 평균), 원/달러 {num(fxl['usdkrw']):,.1f}원",
         [f"국고채 10년 금리는 6개월 전보다 {abs(d6):.2f}%p {'올랐고' if d6 > 0 else '내렸고'}, 국고채 3년은 {num(k3['ktb_3y']):.2f}%입니다.",
          f"원/달러 환율은 {fxl['date'].replace('-', '.')} 기준 {num(fxl['usdkrw']):,.1f}원으로 1년 전({num(fxy['usdkrw']):,.1f}원)보다 {abs(num(fxl['usdkrw']) - num(fxy['usdkrw'])):,.1f}원 {'올랐습니다' if num(fxl['usdkrw']) > num(fxy['usdkrw']) else '내렸습니다'}."])
tab(s, L, 2.05, CW, '한국 금리'); tab(s, R, 2.05, CW, '원/달러 환율')
c, _ = series_of(rates, 'base_rate', '2019-01')
chart(s, L, CY, CW, CH, LINE, [mlbl(x) for x in c], [('기준금리', series_of(rates, 'base_rate', '2019-01')[1], GREY, 1.5, False), ('국고채 3년', series_of(rates, 'ktb_3y', '2019-01')[1], BLUE, 1.5, False), ('국고채 10년', series_of(rates, 'ktb_10y', '2019-01')[1], TEAL, 2.25, False)], '%', '0.00', label_every=12, skip=12)
wk = fxr[::5] + ([fxl] if fxr[::5][-1] is not fxl else [])
chart(s, R, CY, CW, CH, LINE, [datetime.date.fromisoformat(r['date']) for r in wk], [('원/달러', [num(r['usdkrw']) for r in wk], TEAL, 1.75, False)], '원', '#,##0', label_every=13, skip=13)
source(s, L, '한국은행 ECOS (월평균)'); source(s, R, '한국은행 ECOS (일별 15:30 종가, 주 단위로 표시)')

pc, gq = last(prices, 'cpi_yoy'), last(gdp, 'gdp_yoy')
pp = last(prices, 'ppi_yoy')
s = page('01 거시 경제', '2. 물가와 성장',
         f"소비자물가 {num(pc['cpi_yoy']):.1f}%({mlbl(pc['month'])}), 실질 GDP {num(gq['gdp_yoy']):.1f}%(전년동기비, {qlbl(gq['quarter'])})",
         [f"생산자물가 상승률은 {num(pp['ppi_yoy']):.1f}%({mlbl(pp['month'])})로 소비자물가보다 {num(pp['ppi_yoy']) - num(pc['cpi_yoy']) if pp['month'] == pc['month'] else 0:+.1f}%p 높아 비용 부담이 이어집니다." if pp['month'] == pc['month'] else f"생산자물가 상승률은 {num(pp['ppi_yoy']):.1f}%({mlbl(pp['month'])})입니다.",
          f"GDP는 전기비 {num(gq['gdp_qoq']):.1f}% 성장했습니다(계절조정)."])
tab(s, L, 2.05, CW, '한국 물가 상승률'); tab(s, R, 2.05, CW, '한국 GDP 성장률')
c, _ = series_of(prices, 'cpi_yoy', '2019-01')
chart(s, L, CY, CW, CH, LINE, [mlbl(x) for x in c], [('소비자물가', series_of(prices, 'cpi_yoy', '2019-01')[1], TEAL, 2.25, False), ('생산자물가', series_of(prices, 'ppi_yoy', '2019-01')[1], INK, 1.5, False)], '%, 전년동월비', '0.0', label_every=12, skip=12)
gg = [r for r in gdp if r['quarter'] >= '2022Q1']
ch = chart(s, R, CY, CW, CH, XL_CHART_TYPE.COLUMN_CLUSTERED, [qlbl(r['quarter']) for r in gg], [('전기비(계절조정)', [num(r['gdp_qoq']) for r in gg], TEAL, 0, False), ('전년동기비', [num(r['gdp_yoy']) for r in gg], '646D70', 0, False)], '%', '0.0', label_every=4, gap=40, overlap=-10, skip=4)
source(s, L, '한국은행 ECOS'); source(s, R, '한국은행 ECOS (실질)')

wti = [r for r in fx if num(r['wti']) is not None]
wl = wti[-1]; ff, u10 = last(us, 'fed_funds'), last(us, 'ust_10y'); ucpi, upce = last(us, 'cpi_yoy'), last(us, 'core_pce_yoy')
s = page('01 거시 경제', '3. 국제유가와 미국 경제',
         f"WTI {num(wl['wti']):.1f}달러({wl['date'].replace('-', '.')}), 미국 기준금리 {num(ff['fed_funds']):.2f}%, 국채 10년 {num(u10['ust_10y']):.2f}%",
         [f"미국 CPI 상승률은 {num(ucpi['cpi_yoy']):.1f}%({mlbl(ucpi['month'])}), Core PCE는 {num(upce['core_pce_yoy']):.1f}%({mlbl(upce['month'])})입니다.",
          'FRED 일별·월별 값이며, 원 보고서의 WTI 선물(Investing.com) 대신 현물 가격을 씁니다.'])
tab(s, L, 2.05, CW, '국제유가(WTI)'); tab(s, R, 2.05, CW, '미국 금리와 물가')
ww = wti[::5] + ([wl] if wti[::5][-1] is not wl else [])
chart(s, L, CY, CW, CH, LINE, [datetime.date.fromisoformat(r['date']) for r in ww], [('WTI 현물', [num(r['wti']) for r in ww], ORANGE, 1.75, False)], '달러/배럴', '#,##0', label_every=13, skip=13)
c, _ = series_of(us, 'fed_funds')
chart(s, R, CY, CW, CH, LINE, [mlbl(x) for x in c], [('기준금리', series_of(us, 'fed_funds')[1], GREY, 1.5, False), ('국채 10년', series_of(us, 'ust_10y')[1], TEAL, 2.25, False), ('CPI', series_of(us, 'cpi_yoy')[1], BLUE, 1.5, False), ('Core PCE', series_of(us, 'core_pce_yoy')[1], ORANGE, 1.5, False)], '%, 물가는 전년동월비', '0.0', label_every=12, skip=12)
source(s, L, 'FRED (St. Louis Fed)'); source(s, R, 'FRED (St. Louis Fed)')

# ---------- 02 오피스 시장 ----------
va, vs = last(vac, 'a_grade_cbre'), last(vac, 'seoul_reb')
segs = ['CBD A급', 'GBD A급', 'YBD A급', '도심 전체', '강남 전체', '여의도 전체']
rq = sorted({r['quarter'] for r in rent})
rv = {(r['quarter'], r['segment']): num(r['rent_k_per_pyeong']) for r in rent}
lq = rq[-1]
s = page('02 오피스 시장', '1. 공실률 및 임대료',
         f"서울 주요 권역 A급 공실률 {num(va['a_grade_cbre']):.1f}%({qlbl(va['quarter'])}), 서울 전역 {num(vs['seoul_reb']):.1f}%({qlbl(vs['quarter'])})",
         [f"A급 평당 월 실질임대료({qlbl(lq)})는 GBD {f1(rv.get((lq, 'GBD A급')))}천 원, CBD {f1(rv.get((lq, 'CBD A급')))}천 원, YBD {f1(rv.get((lq, 'YBD A급')))}천 원입니다.",
          '부동산원 서울 전역 공실률은 2026년 3분기부터 표본이 바뀐 새 통계표 값이라 이전 분기와 바로 비교할 때 주의가 필요합니다.'])
tab(s, L, 2.05, CW, '공실률 추이'); tab(s, R, 2.05, CW, '평당 월 실질임대료 추이')
chart(s, L, CY, CW, CH, XL_CHART_TYPE.LINE_MARKERS, [qlbl(r['quarter']) for r in vac], [('주요 권역 A급(CBRE)', [num(r['a_grade_cbre']) for r in vac], TEAL, 2.25, False), ('서울 전역(부동산원)', [num(r['seoul_reb']) for r in vac], GREY, 1.5, False)], '%', '0.0', label_every=1)
cols = [TEAL, BLUE, ORANGE, TEAL, BLUE, ORANGE]  # 같은 권역은 같은 색, 부동산원 전체는 점선
rc = chart(s, R, CY, CW, CH, LINE, [qlbl(q) for q in rq], [(sg, [rv.get((q, sg)) for q in rq], cl, 2 if i < 3 else 1.25, i >= 3) for i, (sg, cl) in enumerate(zip(segs, cols))], '천 원/평·월', '0.0', label_every=2, end_pos='dash_only')
rc.value_axis.minimum_scale = 40  # 선 사이 간격을 넓혀 끝 숫자가 겹치지 않게
if '2026Q3' in rq: divider(s, rc, R, CY, CW, CH, len(rq), rq.index('2026Q3'), '부동산원 표본 개편 →')
source(s, L, f"CBRE Research(A급, '{va['quarter'][2:4]} {va['quarter'][5]}Q까지 수동 입력), 한국부동산원 R-ONE")
source(s, R, f"CBRE Research, 한국부동산원 자료 재구성 ({qlbl(lq)}까지 수동 입력). 실선은 CBRE A급, 같은 색 점선은 부동산원 권역 전체. 음영 구간은 표본 개편(여의도마포→여의도)으로 기준이 다름")

dl = deals[-1]; dsum = sum(num(dl[k]) or 0 for k in ('office', 'logistics', 'retail', 'hotel'))
yrs = [r['year'] for r in supply]; stot = {r['year']: sum(num(r[k]) or 0 for k in ('cbd', 'gbd', 'ybd')) for r in supply}
peak = max(stot, key=stot.get)
s = page('02 오피스 시장', '2. 거래 규모와 공급',
         f"상업용 부동산 거래 {dsum:.1f}조 원({qlbl(dl['quarter'])}), 이 중 오피스 {num(dl['office']):.1f}조 원",
         [f"A급 신규 공급은 {yrs[0]}~{yrs[1]}년 연 {(stot[yrs[0]] + stot[yrs[1]]) / 2:.0f}만㎡로 적다가 {peak}년 {stot[peak]:.0f}만㎡로 가장 많습니다(Colliers).",
          '거래규모와 공급 예정은 민간 리포트를 손으로 옮긴 값이라 새 리포트가 나올 때 갱신됩니다.'])
tab(s, L, 2.05, CW, '상업용 부동산 거래규모 (조 원)'); tab(s, R, 2.05, CW, '연도별 Grade A 공급 예정 (만㎡)')
chart(s, L, CY, CW, CH, XL_CHART_TYPE.COLUMN_STACKED, [qlbl(r['quarter']) for r in deals], [(nm, [num(r[k]) for r in deals], cl, 0, False) for nm, k, cl in (('오피스', 'office', TEAL), ('물류', 'logistics', BLUE), ('리테일', 'retail', ORANGE), ('호텔', 'hotel', GREY))], '조 원', '0.0', label_every=0, gap=40, overlap=100, skip=4)
chart(s, R, CY, CW, CH, XL_CHART_TYPE.COLUMN_STACKED, yrs, [(nm, [num(r[k]) for r in supply], cl, 0, False) for nm, k, cl in (('CBD', 'cbd', TEAL), ('GBD', 'gbd', BLUE), ('YBD', 'ybd', ORANGE))], '만㎡', '0.0', label_every=1, gap=60, overlap=100)
source(s, L, f"코람코자산신탁 R&S, 알스퀘어 ({qlbl(dl['quarter'])}까지 수동 입력)"); source(s, R, 'Colliers Korea (수동 입력)')

rq3 = region[0]['quarter'] if region else ''
# 3. 권역 지도와 권역별 현황 (대시보드 '권역 지도'·'권역별 공실률·임대료')
s = page('02 오피스 시장', '3. 권역 지도와 권역별 현황',
         f"부동산원 권역별 공실률({qlbl(rq3)}): " + ', '.join(f"{r['region']} {num(r['vacancy']):.1f}%" for r in region),
         ['지도에 색칠한 구는 권역 위치를 보여 주는 표시이며, 부동산원 권역 경계와 정확히 같지는 않습니다.',
          '임대료는 부동산원 평당 월 임대료(등급 구분 없음), A급 실질임대료는 인센티브를 반영한 CBRE 값입니다.'])
tab(s, L, 2.05, CW, '서울 3대 업무권역 위치'); tab(s, R, 2.05, CW, f'권역별 공실률·임대료 ({qlbl(rq3)})')
arent = {sg[:3]: rv.get((lq, sg)) for sg in ('CBD A급', 'GBD A급', 'YBD A급')}
if SEOUL:
    sc = min(CW / SEOUL['w'], (CH - 0.05) / SEOUL['h']); ox = L + (CW - SEOUL['w'] * sc) / 2; oy = CY + 0.02
    home = {g: m for m in MAPR for g in m[2]}
    import re as _re
    for g, d in SEOUL['gu'].items():
        for sub in _re.findall(r'M[^M]+', d):
            pts = [(float(a), float(b)) for a, b in _re.findall(r'(-?[\d.]+),(-?[\d.]+)', sub)]
            if len(pts) < 3: continue
            fb = s.shapes.build_freeform(Inches(ox + pts[0][0] * sc), Inches(oy + pts[0][1] * sc), scale=1.0)
            fb.add_line_segments([(Inches(ox + x_ * sc), Inches(oy + y_ * sc)) for x_, y_ in pts[1:]], close=True)
            shp = fb.convert_to_shape(); shp.shadow.inherit = False
            shp.fill.solid(); shp.fill.fore_color.rgb = rgb(home[g][3] if g in home else 'F1F3F4')
            if g in home:
                from pptx.oxml.ns import qn as _qn
                from lxml import etree as _et
                clr = shp.fill._xPr.find('.//' + _qn('a:srgbClr'))
                a_ = _et.SubElement(clr, _qn('a:alpha')); a_.set('val', '35000')
            shp.line.color.rgb = rgb('FFFFFF'); shp.line.width = Pt(0.5)
            shp.name = f'구 {g}'
    for key, name, gus, col, at, lab in MAPR:
        r = next((x for x in region if str(x['region']).startswith(key)), None)
        if not r: continue
        ax_, ay_ = ox + at[0] * sc, oy + at[1] * sc; lx, ly = ox + lab[0] * sc, oy + lab[1] * sc
        ey = ly - 0.43 if ly > ay_ else ly  # 글상자 아래쪽에 있는 점이면 위 끝, 위쪽이면 아래 끝에 선을 붙인다
        ln = s.shapes.add_connector(1, Inches(ax_), Inches(ay_), Inches(lx), Inches(ey)); ln.line.color.rgb = rgb(col); ln.line.width = Pt(1.25)
        dot = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(ax_ - 0.04), Inches(ay_ - 0.04), Inches(0.08), Inches(0.08))
        dot.fill.solid(); dot.fill.fore_color.rgb = rgb(col); dot.line.fill.background(); dot.shadow.inherit = False
        lb = text(s, lx - 0.6, ly - 0.36, 1.2, 0.36, [name, f"{num(r['vacancy']):.1f}%"], 9, True, col, PP_ALIGN.CENTER)
        lb.text_frame.paragraphs[1].runs[0].font.size = Pt(13); lb.text_frame.paragraphs[1].runs[0].font.color.rgb = rgb(INK)
    text(s, L + CW - 0.6, CY + 0.02, 0.55, 0.2, '서울', 8, False, MUTE, PP_ALIGN.RIGHT)
rows = [('권역', '공실률', '임대료(평당 천 원)', 'A급 실질임대료')]
for r in region:
    rows.append((r['region'], f"{num(r['vacancy']):.1f}%", f1(num(r['rent_k_py'])), f1(arent.get(str(r['region'])[:3])) if str(r['region'])[:3] in arent else '–'))
table(s, R, CY + 0.05, CW, rows, [1.2, 0.8, 1.17, 1.37], 8.5)
cr = chart(s, R, CY + 0.05 + 0.24 * len(rows) + 0.3, CW, CH - 0.24 * len(rows) - 0.35, XL_CHART_TYPE.BAR_CLUSTERED, [r['region'] for r in region][::-1],
           [('공실률(%)', [num(r['vacancy']) for r in region][::-1], TEAL, 0, False)], None, '0.0', label_every=1, legend=False, gap=60)
cr.value_axis.visible = False; cr.value_axis.has_major_gridlines = False
text(s, R, CY + 0.05 + 0.24 * len(rows) + 0.08, CW, 0.2, '공실률 막대 (%)', 8, False, '7C7C7C')
source(s, L, '서울시 행정구역 경계(southkorea/seoul-maps), 한국부동산원 R-ONE')
source(s, R, f'한국부동산원 R-ONE 임대동향조사({qlbl(rq3)}), CBRE Research(A급 실질임대료 {qlbl(lq)}, 평당 월 천 원)')

s = page('02 오피스 시장', '4. 권역별 임대료와 공실률 추이',
         f"부동산원 평당 월 임대료({qlbl(rq3)}, 천 원): " + ', '.join(f"{str(r['region']).split('(')[0]} {f1(num(r['rent_k_py']))}" for r in region) ,
         ['부동산원은 등급 구분 없이 표본 전체를 본 값이라 A급만 본 CBRE 공실률과 기준이 다릅니다.',
          '2026년 3분기부터 표본과 권역이 바뀌어(여의도마포 → 여의도) 개편 전후 값을 다른 계열로 나눴습니다.'])
tab(s, L, 2.05, CW, f'권역별 평당 월 임대료 ({qlbl(rq3)})'); tab(s, R, 2.05, CW, '권역별 공실률 추이')
c = chart(s, L, CY, CW, CH, XL_CHART_TYPE.COLUMN_CLUSTERED, [r['region'] for r in region], [('임대료', [num(r['rent_k_py']) for r in region], BLUE, 0, False)], '천 원/평·월', '0.0', label_every=1, gap=80)
tr = rtrend
chart(s, R, CY, CW, CH, XL_CHART_TYPE.LINE_MARKERS, [qlbl(r['quarter']) for r in tr],
      [('CBD', [num(r['cbd']) for r in tr], TEAL, 2, False), ('GBD', [num(r['gbd']) for r in tr], BLUE, 1.5, False), ('YBD(여의도·마포)', [num(r['ybd']) for r in tr], ORANGE, 1.5, False),
       ('CBD(개편 후)', [num(r['cbd_new']) for r in tr], TEAL, 2, True), ('GBD(개편 후)', [num(r['gbd_new']) for r in tr], BLUE, 1.5, True), ('YBD(개편 후 여의도)', [num(r['ybd_new']) for r in tr], ORANGE, 1.5, True)], '%', '0.0', label_every=4)
source(s, L, '한국부동산원 R-ONE 상업용부동산 임대동향조사'); source(s, R, '한국부동산원 R-ONE (2026년 3분기 표본 개편)')

# 5. 공실률 전망과 오차 범위 (권역별 3개 차트, 대시보드 '공실률 전망과 오차 범위')
ol = outlook
pk = max((r for r in ol if r['year'].endswith('E') and num(r['cbd_base']) is not None), key=lambda r: num(r['cbd_base']), default=None)
s = page('02 오피스 시장', '5. 공실률 전망과 오차 범위 (1~3년)',
         (f"Newmark 전망상 CBD 공실률은 {pk['year'].rstrip('E')}년 {num(pk['cbd_base']):.1f}%까지 상승" if pk else 'Newmark 권역별 공실률 전망') + ', 점선은 과거 변동폭 80% 범위',
         ['기본선은 Newmark Research 권역별 전망, 범위는 부동산원 권역별 공실률이 1·2·3년 뒤 실제로 움직인 폭의 80%가 들어오는 크기입니다.',
          '금리·BSI 회귀, 권역 패널, 추세, 착공 기반 공급 모델 모두 "1년 뒤에도 그대로"보다 꾸준히 낫지 않아 예측모델 대신 이 방식을 씁니다.'])
TW = (9.12 - 0.2) / 3
for n_, (k_, nm_, col_) in enumerate((('cbd', 'CBD', TEAL), ('gbd', 'GBD', BLUE), ('ybd', 'YBD', ORANGE))):
    tx = L + n_ * (TW + 0.1)
    tab(s, tx, 2.05, TW, nm_)
    act = [num(r[k_]) for r in ol]; base = [num(r[f'{k_}_base']) for r in ol]
    lastact = max((i for i, v in enumerate(act) if v is not None), default=None)
    if lastact is not None and base[lastact] is None: base[lastact] = act[lastact]  # 실적 끝점과 전망선을 잇는다
    chart(s, tx, CY + 0.2, TW, CH - 0.2, XL_CHART_TYPE.LINE_MARKERS, [r['year'][2:4] + ('E' if r['year'].endswith('E') else '') for r in ol],
          [('실적', act, INK, 2, False), ('기본(Newmark)', base, col_, 2, False), ('오차 하단', [num(r[f'{k_}_lo']) for r in ol], GREY, 1, True), ('오차 상단', [num(r[f'{k_}_hi']) for r in ol], GREY, 1, True)],
          None, '0.0', label_every=2, skip=1, legend=False)
    text(s, tx, CY - 0.02, 1.2, 0.16, '(%, E는 전망)', 8, False, '7C7C7C')
    leg = text(s, tx + 1.0, CY - 0.02, TW - 1.05, 0.16, '', 7.5, False, MUTE, PP_ALIGN.RIGHT)
    para = leg.text_frame.paragraphs[0]; para.runs[0].text = ''
    for t_, c_ in (('━ 실적  ', INK), ('━ 기본  ', col_), ('┅ 80% 범위', GREY)):
        rr = para.add_run(); rr.text = t_; rr.font.size = Pt(7.5); rr.font.name = FONT; rr.font.color.rgb = rgb(c_)
source(s, L, 'Newmark Research(기본선, 수동 입력), 한국부동산원 R-ONE(변동폭). 두 기관은 조사 대상이 달라 범위는 대략적인 불확실성 크기로만 봐 주세요')

# 6. 하우스별 전망과 적중도 (대시보드 '하우스별 공실률 전망 비교'·'과거 전망은 얼마나 맞았나')
errs = [hit_err(r) for r in HOUSE_HIT]
near = sum(1 for e in errs if abs(e) <= 0.5); over = sum(1 for e in errs if e < -0.5)
s = page('02 오피스 시장', '6. 하우스별 공실률 전망과 적중도',
         f"과거 전망 {len(HOUSE_HIT)}건 중 {near}건이 실제와 0.5%p 안쪽이거나 범위 안, {over}건은 공실률을 높게 봄" if HOUSE_HIT else '하우스별 공실률 전망 비교',
         ['하우스마다 조사 대상과 권역 경계가 달라 같은 시점이라도 숫자가 다릅니다.',
          '하우스 전망은 방향은 대체로 맞지만 1년 뒤 수준은 ±1%p 정도 빗나갈 수 있다고 보는 것이 안전합니다.'])
tab(s, L, 2.05, CW, '하우스별 공실률 전망 (%)'); tab(s, R, 2.05, CW, '과거 전망과 실제 (%)')
table(s, L, CY + 0.05, CW, [('하우스', '발표', '대상', '서울', 'CBD', 'GBD', 'YBD')] + HOUSE_FC, [0.72, 0.62, 0.78, 0.7, 0.7, 0.5, 0.52], 6.5)
if HOUSE_HIT:
    fc = lambda r: f"{r['f']:.1f}" if r.get('f') is not None else (f"{r['lo']:g}~{r['hi']:g}" if r.get('lo') is not None else f"{r['hi']:g} 미만")
    hrows = [('하우스', '발표', '대상', '권역', '전망', '실제', '차이')]
    hcol = {}
    for i_, (r, e) in enumerate(zip(HOUSE_HIT, errs), 1):
        hrows.append((r['h'], r['d'], r['t'], r['r'], fc(r), f"{r['a']:.1f}", '범위 안' if e == 0 else f"{e:+.1f}%p"))
        hcol[(i_, 6)] = TEAL if abs(e) <= 0.5 else (BLUE if e < 0 else ORANGE)
    table(s, R, CY + 0.05, CW, hrows, [0.78, 0.6, 0.55, 0.55, 0.72, 0.6, 0.74], 7, colors=hcol)
source(s, L, 'Savills, CBRE, 알스퀘어, 젠스타메이트, Newmark 공개 리포트·보도자료')
source(s, R, '차이 = 실제 − 전망(범위 전망은 범위 끝까지 거리). 2026년 대상은 3분기 실적으로 중간 점검')

# ---------- 03 선행지표 ----------
fl, bl = firms[-1], last(bsi, 'bsi_all')
s = page('03 임차 수요·공급 선행지표', '1. 기업 수와 체감경기',
         f"국내 활동기업 {num(fl['active_firms_k']):,.0f}천 개({fl['year']}년), 전산업 업황 BSI {num(bl['bsi_all']):.0f}({mlbl(bl['month'])})",
         [f"비제조업 BSI는 {num(bl['bsi_nonmfg']):.0f}으로, 100보다 낮으면 경기를 나쁘게 보는 기업이 더 많다는 뜻입니다.",
          '활동기업 수는 KOSIS 기업생태계 행정통계(연 1회)입니다.'])
tab(s, L, 2.05, CW, '국내 활동기업 수 (천 개)'); tab(s, R, 2.05, CW, '기업 체감경기(BSI)')
chart(s, L, CY, CW, CH, XL_CHART_TYPE.COLUMN_CLUSTERED, [r['year'] for r in firms], [('활동기업 수', [num(r['active_firms_k']) for r in firms], TEAL, 0, False)], '천 개', '#,##0', label_every=1, gap=60)
c, _ = series_of(bsi, 'bsi_all')
chart(s, R, CY, CW, CH, LINE, [mlbl(x) for x in c], [('전산업', series_of(bsi, 'bsi_all')[1], TEAL, 2.25, False), ('비제조업', series_of(bsi, 'bsi_nonmfg')[1], GREY, 1.5, False)], '지수', '#,##0', label_every=12, skip=12)
source(s, L, '통계청 KOSIS'); source(s, R, '한국은행 ECOS')

el, cl = emp[-1], last(cons, 'starts_12m')
s = page('03 임차 수요·공급 선행지표', '2. 고용과 착공',
         f"서울 고용률 {num(el['seoul']):.1f}%, 경기 {num(el['gyeonggi']):.1f}%({mlbl(el['month'])}), 상업용 착공 {num(cl['starts_12m']):,.0f}만㎡(최근 12개월)",
         [f"상업용 건축 허가는 최근 12개월 {num(cl['permits_12m']):,.0f}만㎡입니다({mlbl(cl['month'])}, 전국, 업무시설 포함).",
          '고용률은 2022년 조사표 변경, 2023년 표본 개편 이력이 있어 긴 기간을 비교할 때 주의가 필요합니다.'])
tab(s, L, 2.05, CW, '서울·경기 고용률'); tab(s, R, 2.05, CW, '상업용 건축 착공·허가 (최근 12개월 합계)')
c = [r['month'] for r in emp]
chart(s, L, CY, CW, CH, LINE, [mlbl(x) for x in c], [('서울', [num(r['seoul']) for r in emp], TEAL, 2.25, False), ('경기', [num(r['gyeonggi']) for r in emp], BLUE, 1.5, False)], '%', '0.0', label_every=12, skip=12)
c, _ = series_of(cons, 'starts_12m', '2019-01')
chart(s, R, CY, CW, CH, LINE, [mlbl(x) for x in c], [('착공', series_of(cons, 'starts_12m', '2019-01')[1], TEAL, 2.25, False), ('허가', series_of(cons, 'permits_12m', '2019-01')[1], GREY, 1.5, False)], '만㎡', '#,##0', label_every=12, skip=12)
source(s, L, '통계청 KOSIS 경제활동인구조사'); source(s, R, '한국은행 ECOS')

# ---------- 출처 ----------
s = page('Appendix', '출처와 기준', f'{TODAY.year}.{TODAY.month:02d}.{TODAY.day:02d} 대시보드 자료로 자동 생성한 파일입니다', None)
src_rows = [('출처', '지표'),
            ('한국은행 ECOS', '기준금리, 국고채, 원/달러, 소비자·생산자물가, GDP, BSI, 상업용 건축 착공·허가'),
            ('FRED', '미국 기준금리·국채 10년·CPI·Core PCE, WTI'),
            ('통계청 KOSIS', '서울·경기 고용률, 국내 활동기업 수'),
            ('한국부동산원 R-ONE', '서울·권역별 공실률·임대료'),
            ('CBRE Research', 'A급 공실률, A급 실질임대료 (수동)'),
            ('Colliers Korea', 'Grade A 공급 예정 (수동)'),
            ('Newmark Research', '권역별 공실률 실적·전망 (수동)'),
            ('코람코 R&S, 알스퀘어', '상업용 부동산 거래규모 (수동)'),
            ('Savills 외', '하우스별 공실률 전망 (공개 자료 인용)')]
table(s, L, 1.45, 9.1, src_rows, [2.4, 6.7], 8)
text(s, L, 4.4, 9.1, 0.5, ['청록 배지가 붙은 대시보드 지표는 매주 자동으로 받아오고, 민간 리포트 수치는 새 보고서가 나올 때 직접 입력합니다.',
                          '민간 리서치 수치의 저작권은 각 사에 있습니다. 차트는 PowerPoint에서 데이터 편집으로 바로 고칠 수 있습니다.'], 8, False, MUTE)

prs.core_properties.title = '오피스 시장 대시보드 주간 지표 리포트'
prs.save(OUT)

try:
    json.dump(SUMMARY, open(os.path.join(os.path.dirname(os.path.abspath(OUT)), 'report_summary.json'), 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
except Exception as e:
    print('summary skipped:', e)
print('wrote', OUT, len(prs.slides), 'slides')
