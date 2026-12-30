"""월간(또는 분기 공실률 발표 주) 메일 본문(HTML)을 만든다. build_pptx.py 가 남긴 report_summary.json 을 쓴다.
사용: python3 scripts/build_email.py report_summary.json <차트 이미지 폴더> <출력 폴더>
출력: email.html(메일용, 이미지는 attachments.txt 순서대로 cid:att0, att1, …), preview.html(미리보기용, 이미지 파일 경로), subject.txt
차트 이미지(map.png, vac.png)는 scripts/email_shots.js 로 공개본 화면에서 잘라 만든다."""
import json, os, sys, html

SUM, IMG, OUT = sys.argv[1:4]
# 4번째 인자: monthly(기본, 매달 셋째 주 월요일) 또는 quarter(부동산원 분기 공실률 발표 주)
KIND = sys.argv[4] if len(sys.argv) > 4 else 'monthly'
TAG = '[분기 공실률]' if KIND == 'quarter' else '[월간]'
BRIEF = '오피스 시장 분기 공실률 브리프' if KIND == 'quarter' else '오피스 시장 월간 브리프'
d = json.load(open(SUM, encoding='utf-8'))
BASE = 'https://growthstrategyteam-ctrl.github.io/office-dashboard/'  # 공개 페이지(파일 내려받기)
DASH = BASE  # 이미지·버튼을 누르면 로그인 없이 열리는 공개 페이지로 간다
# 메일에 넣는 대시보드 화면(email_shots.js 가 만든 PNG). 있는 것만 순서대로 cid:att0, att1, … 로 붙는다
SHOTS = [('map.png', '서울 3대 업무권역 공실률·임대료 지도', '권역 지도'), ('rent.png', '권역별 평당 월 실질임대료 차트', '평당 월 실질임대료'), ('vac.png', '공실률 추이 차트', '공실률 추이')]
TEAL, INK, MUTE, LINE, BG = '#00BBAB', '#161819', '#646D70', '#E3E6E8', '#F5F7F8'
SIG = {'landlord': ('임대인 우위', '#E07A00'), 'neutral': ('균형', '#7C858A'), 'tenant': ('임차인 우위', '#3D63F0')}
e = html.escape
y, m, dd = d['asof'].split('-')
date_ko = f'{y}년 {int(m)}월 {int(dd)}일'
vname, vcolor = SIG[d['verdict']]
c = d['counts']
FONT = ""  # 글꼴은 바깥 표 한 곳에만 지정하고 안쪽은 물려받는다(메일 크기 절약)
FONT0 = "font-family:'Apple SD Gothic Neo','Malgun Gothic',Arial,sans-serif;"


def kpi_cell(k):
    return (f'<td width="33%" valign="top" style="padding:6px">'
            f'<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border:1px solid {LINE};border-top:3px solid {TEAL};border-radius:6px">'
            f'<tr><td style="padding:9px 10px;{FONT}">'
            f'<div style="font-size:12px;color:{MUTE};white-space:nowrap">{e(k["label"])}</div>'
            f'<div style="font-size:19px;font-weight:700;color:{INK};margin-top:2px;white-space:nowrap">{e(k["value"])}</div>'
            f'<div style="font-size:11px;color:{MUTE};margin-top:2px">{e(k["note"])}</div></td></tr></table></td>')


kpis = d['kpi']
kpi_rows = ''.join('<tr>' + ''.join(kpi_cell(k) for k in kpis[i:i + 3]) + '</tr>' for i in range(0, len(kpis), 3))

notes = ''.join(
    f'<tr><td valign="top" style="padding:6px 10px 6px 0;{FONT}"><span style="display:inline-block;width:20px;height:20px;line-height:20px;border-radius:10px;background:{TEAL};color:#fff;font-size:12px;font-weight:700;text-align:center">{i}</span></td>'
    f'<td style="padding:6px 0;font-size:14px;line-height:1.6;color:{INK};{FONT}">{e(t)}</td></tr>'
    for i, t in enumerate(d['note'], 1))

phase_rows = ''.join(
    f'<tr><td style="padding:7px 8px;border-bottom:1px solid {LINE};font-size:13px;color:{INK};{FONT}">{e(p["name"])}</td>'
    f'<td style="padding:7px 8px;border-bottom:1px solid {LINE};font-size:13px;color:{INK};{FONT}">{e(p["value"])}</td>'
    f'<td style="padding:7px 8px;border-bottom:1px solid {LINE};font-size:13px;font-weight:700;color:{SIG[p["signal"]][1]};white-space:nowrap;{FONT}">● {SIG[p["signal"]][0]}</td></tr>'
    for p in d['phase'])

f1 = lambda v: '–' if v is None else f'{v:,.1f}'
aq = d.get('a_rent_quarter') or ''
aql = f"'{aq[2:4]} {aq[5]}Q" if len(aq) == 6 else aq
reg_rows = ''.join(
    f'<tr><td style="padding:8px;border-bottom:1px solid {LINE};font-size:13px;font-weight:700;color:{INK};white-space:nowrap;{FONT}">{e(r["region"])}</td>'
    f'<td align="right" style="padding:8px;border-bottom:1px solid {LINE};font-size:13px;color:{INK};{FONT}">{f1(r["vacancy"])}%</td>'
    f'<td align="right" style="padding:8px;border-bottom:1px solid {LINE};font-size:13px;color:{INK};{FONT}">{f1(r["rent_py"])}</td>'
    f'<td align="right" style="padding:8px;border-bottom:1px solid {LINE};font-size:13px;color:{INK};{FONT}">{f1(r["a_rent"])}</td></tr>'
    for r in d['region'])
rq = d['region'][0]['quarter'] if d['region'] else ''
rql = f"'{rq[2:4]} {rq[5]}Q" if len(rq) == 6 else rq


def th(t, align='left'):
    return f'<th align="{align}" style="padding:7px 8px;background:{BG};font-size:12px;font-weight:600;color:{MUTE};white-space:nowrap;{FONT}">{t}</th>'


def section(title):
    return (f'<tr><td style="padding:26px 28px 8px;{FONT}"><div style="font-size:16px;font-weight:700;color:{INK}">'
            f'<span style="display:inline-block;width:4px;height:15px;background:{TEAL};margin-right:8px;vertical-align:-2px"></span>{title}</div></td></tr>')


def button(label, url, primary):
    st = f'background:{TEAL};color:#ffffff;border:1px solid {TEAL};' if primary else f'background:#ffffff;color:{TEAL};border:1px solid {TEAL};'
    return (f'<td style="padding:4px"><a href="{url}" target="_blank" style="display:inline-block;padding:10px 16px;border-radius:20px;{st}'
            f'font-size:14px;font-weight:700;text-decoration:none;{FONT}">{label}</a></td>')


def page(srcs):
    """srcs: SHOTS 순서대로 (그림 주소, 설명, 캡션) 목록"""
    imgs = ''
    last = None
    for row in srcs:
        src, alt, cap = row[:3]
        if len(row) > 3 and row[3] != last:
            last = row[3]
            imgs += f'<tr><td style="padding:26px 28px 2px;"><div style="font-size:16px;font-weight:700;color:{INK}"><span style="display:inline-block;width:4px;height:15px;background:{TEAL};margin-right:8px;vertical-align:-2px"></span>{html.escape(last)}</div></td></tr>'
        imgs += (f'<tr><td style="padding:10px 28px 0"><a href="{DASH}" target="_blank" style="text-decoration:none"><img src="{src}" width="584" alt="{alt}" style="display:block;width:100%;max-width:584px;height:auto;border:1px solid {LINE};border-radius:6px"></a></td></tr>'
                 f'<tr><td style="padding:4px 28px 0;font-size:11px;color:{MUTE};{FONT}">{cap} (대시보드 화면) · 누르면 대시보드가 열립니다</td></tr>')
    return f'''<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>{BRIEF}</title></head>
<body style="margin:0;padding:0;background:{BG}">
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:{BG};{FONT0}"><tr><td align="center" style="padding:24px 12px;{FONT0}">
<table role="presentation" width="640" cellpadding="0" cellspacing="0" style="width:100%;max-width:640px;background:#ffffff;border-radius:10px;overflow:hidden;border:1px solid {LINE};{FONT0}">
<tr><td bgcolor="#E6F8F6" style="background:#E6F8F6;border-bottom:3px solid {TEAL};padding:24px 28px;{FONT}">
<div style="font-size:12px;color:{MUTE};letter-spacing:.02em">경영지원본부 성장전략팀 · {date_ko} 기준</div>
<div style="font-size:24px;font-weight:700;color:{INK};margin-top:6px">🏢 {BRIEF}</div>
<table role="presentation" cellpadding="0" cellspacing="0" style="margin-top:16px"><tr><td bgcolor="#007F74" style="border-radius:24px;background:#007F74">
<a href="{DASH}" target="_blank" style="display:inline-block;padding:12px 22px;border-radius:24px;background:#007F74;color:#ffffff;font-size:15px;font-weight:700;text-decoration:none;{FONT}">📊 대시보드 보러 가기 →</a>
</td></tr></table>
</td></tr>
<tr><td style="padding:22px 28px 0;{FONT}">
<table role="presentation" cellpadding="0" cellspacing="0"><tr>
<td style="padding:8px 14px;border-radius:20px;background:#FFF4E8;border:1px solid {vcolor};font-size:15px;font-weight:700;color:{vcolor};{FONT}">● 시장 국면: {vname}</td>
<td style="padding-left:10px;font-size:13px;color:{MUTE};{FONT}">임대인 우위 {c["landlord"]} · 균형 {c["neutral"]} · 임차인 우위 {c["tenant"]}</td>
</tr></table></td></tr>
{section('이번 호 한눈에')}
<tr><td style="padding:0 28px"><table role="presentation" width="100%" cellpadding="0" cellspacing="0">{notes}</table></td></tr>
{section('핵심 지표')}
<tr><td style="padding:0 22px"><table role="presentation" width="100%" cellpadding="0" cellspacing="0">{kpi_rows}</table></td></tr>
{section(f'권역별 현황 ({rql})')}
<tr><td style="padding:0 28px"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse">
<tr>{th('권역')}{th('공실률', 'right')}{th('임대료', 'right')}{th('A급 실질임대료', 'right')}</tr>{reg_rows}</table>
<div style="font-size:11px;color:{MUTE};margin-top:6px;{FONT}">공실률·임대료는 한국부동산원(평당 월 천 원), A급 실질임대료는 CBRE({aql}). 부동산원은 2026년 3분기부터 표본이 개편됐습니다.</div></td></tr>
{imgs}
{section('시장 국면 신호')}
<tr><td style="padding:0 28px"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse">
<tr>{th('지표')}{th('현재')}{th('판정')}</tr>{phase_rows}</table></td></tr>
<tr><td style="padding:28px 28px 6px"><table role="presentation" width="100%" cellpadding="0" cellspacing="0"><tr><td align="center" bgcolor="#007F74" style="border-radius:8px;background:#007F74">
<a href="{DASH}" target="_blank" style="display:block;padding:16px 20px;border-radius:8px;background:#007F74;color:#ffffff;font-size:17px;font-weight:700;text-decoration:none;text-align:center;{FONT}">📊 대시보드에서 전체 지표 보기 →</a>
</td></tr></table></td></tr>
<tr><td align="center" style="padding:4px 22px 8px"><table role="presentation" cellpadding="0" cellspacing="0"><tr>
{button('⬇ PPT 리포트', BASE + 'office_market_report.pptx', False)}{button('⬇ 엑셀 원데이터', BASE + 'office_market_data.xlsx', False)}
</tr></table></td></tr>
<tr><td style="padding:18px 28px 24px;border-top:1px solid {LINE};font-size:11px;line-height:1.6;color:{MUTE};{FONT}">
출처: 한국은행 ECOS, 통계청 KOSIS(고용률·활동기업, 시범서비스 기반), 한국부동산원 R-ONE, FRED, CBRE·Colliers·Newmark·코람코·알스퀘어 등 공개 리포트. 민간 리서치 수치의 저작권은 각 사에 있으며, 해석은 참고용입니다.<br>
대시보드는 매주 월요일 자동 갱신됩니다. 이 메일은 매달 둘째 주 월요일, 그리고 부동산원 분기 공실률이 새로 나온 주에 성장전략팀이 확인해 보냅니다.</td></tr>
</table></td></tr></table></body></html>'''


os.makedirs(OUT, exist_ok=True)
has = lambda n: os.path.exists(os.path.join(IMG, n))
avail = [x for x in SHOTS if has(x[0])]
FULL = has('shots.json')  # email_shots.js ... full 로 찍었으면 대시보드 전 항목을 섹션별로 넣는다
if FULL:
    avail = [(d['file'], d['title'] or d['section'], d['title'], d['section']) for d in json.load(open(os.path.join(IMG, 'shots.json'), encoding='utf-8')) if has(d['file'])]
open(os.path.join(OUT, 'email.html'), 'w', encoding='utf-8').write(page([(f'cid:att{k}', *r[1:]) for k, r in enumerate(avail)]))
open(os.path.join(OUT, 'preview.html'), 'w', encoding='utf-8').write(page([(os.path.abspath(os.path.join(IMG, r[0])), *r[1:]) for r in avail]))
open(os.path.join(OUT, 'attachments.txt'), 'w', encoding='utf-8').write('\n'.join(r[0] for r in avail))  # create_draft 첨부 순서
open(os.path.join(OUT, 'subject.txt'), 'w', encoding='utf-8').write(f'{TAG} 오피스 시장 브리프 ({y}.{m}.{dd}) · 시장 국면 {vname}')
print('wrote', OUT)
