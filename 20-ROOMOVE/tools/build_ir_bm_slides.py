"""ROOMOVE IR 덱용 BM 장표(본문 3 + 부록 3)를 팀 톤으로 만든다 (2026-11-29).
- 기준 덱(구글 슬라이드 내려받기)의 CONTENT 레이아웃을 쓰고, 자리표시자 서식은 7쪽(COMPETITION)에서 복사한다.
- 숫자는 ROOMOVE 3개년 BM v4(기본 시나리오)를 엑셀에서 읽은 JSON에서만 가져온다.
  NOW = 지금 엑셀 값(사용자 시험 값 포함), A = 자동화율 0·20·40%·고정 인력 4·5·6명(임시 사본에서 계산),
  B = A + 나머지 시험 값 4개도 처음 값(제휴처 이용료 예, 가입→계획 40%, 유료 광고 70%, 서버 월 400만 원).
사용: python build_ir_bm_slides.py <기준 덱.pptx> <값.json> <출력.pptx>"""
import sys, copy, json
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
from pptx.oxml.ns import qn

SRC, VALS, OUT = sys.argv[1], sys.argv[2], sys.argv[3]
V = json.load(open(VALS, encoding='utf-8'))
NOW, A, B = V['NOW'], V['A'], V['B']
def g(d, key): return d[key][1:4]

INK = RGBColor(0x11, 0x11, 0x13); SUB = RGBColor(0x6B, 0x6B, 0x70); LIGHT = RGBColor(0xF3, 0xF3, 0xF5)
ACC = RGBColor(0x3D, 0x38, 0xF5); LAV = RGBColor(0xE9, 0xE8, 0xFF); LINE = RGBColor(0xD4, 0xD4, 0xD8)
MUTE = RGBColor(0x9A, 0x9A, 0xA1); WHITE = RGBColor(0xFF, 0xFF, 0xFF); DARK = RGBColor(0x2A, 0x2A, 0x2E)
WARN = RGBColor(0xC1, 0x3A, 0x13)
F = 'Malgun Gothic'

def eok(x, d=1):
    s = f'{abs(x):,.{d}f}'
    return f'({s})' if x < 0 and round(abs(x), d) != 0 else s
def man(x, d=1):  # 원 → 만 원
    v = x / 10000; s = f'{abs(v):,.{d}f}'
    return f'({s})' if v < 0 and round(abs(v), d) != 0 else s
def pct(x, d=0):
    v = x * 100; s = f'{abs(v):,.{d}f}%'
    return f'({s})' if v < 0 else s

prs = Presentation(SRC)
REF = prs.slides[6]; layout = REF.slide_layout

def text(sl, x, y, w, h, t, size=10, bold=False, color=INK, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, runs=None):
    tb = sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)); tf = tb.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0; tf.word_wrap = True; tf.vertical_anchor = anchor
    lines = runs if runs else [[(ln, size, bold, color)] for ln in t.split('\n')]
    for i, parts in enumerate(lines):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph(); para.alignment = align
        for (s, sz, b, c) in parts:
            r = para.add_run(); r.text = s; r.font.size = Pt(sz); r.font.bold = b; r.font.color.rgb = c; r.font.name = F
    return tb

def noshadow(shape):
    spPr = shape._element.spPr
    if spPr.find(qn('a:effectLst')) is None: spPr.append(spPr.makeelement(qn('a:effectLst'), {}))

def box(sl, x, y, w, h, fill, shape=MSO_SHAPE.RECTANGLE, line=None):
    s = sl.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is None: s.fill.background()
    else: s.fill.solid(); s.fill.fore_color.rgb = fill
    if line: s.line.color.rgb = line; s.line.width = Pt(0.75)
    else: s.line.fill.background()
    noshadow(s); return s

def hline(sl, x1, y1, x2, y2, color=LINE, w=0.75):
    ln = sl.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2), Inches(y2)); ln.line.color.rgb = color; ln.line.width = Pt(w)

def circle_no(sl, x, y, n, d=0.3, size=8.5):
    box(sl, x, y, d, d, ACC, MSO_SHAPE.OVAL)
    text(sl, x, y, d, d, n, size, True, WHITE, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)

def fill_ph(sl, label, title, sub, src):
    for ph in sl.placeholders:
        i = ph.placeholder_format.idx
        t = {1: label, 0: title, 2: sub, 3: src}.get(i)
        if t is None: continue
        ph.text_frame.text = t
        refph = [r for r in REF.placeholders if r.placeholder_format.idx == i][0]
        rp = refph.text_frame.paragraphs[0]; para = ph.text_frame.paragraphs[0]
        if rp._p.pPr is not None:
            if para._p.pPr is not None: para._p.remove(para._p.pPr)
            para._p.insert(0, copy.deepcopy(rp._p.pPr))
        if rp.runs and para.runs and rp.runs[0]._r.rPr is not None:
            r = para.runs[0]._r
            if r.rPr is not None: r.remove(r.rPr)
            r.insert(0, copy.deepcopy(rp.runs[0]._r.rPr))

def new_slide(label, title, sub, src):
    s = prs.slides.add_slide(layout); fill_ph(s, label, title, sub, src); return s

PREMISE = ('※ 전제(사용자 시험 값): 팀 인건비 제외(사내벤처라 회사 부담으로 가정)·매니저 업무 자동화 100%(매니저 인건비 0)·'
           '서버·AI 월 200만 원·가입→계획 30%·유료 광고 비중 50%·제휴처 이용료 없음')
def premise(sl, y=4.72, extra=None):
    runs = [[('※ 전제(사용자 시험 값): ', 7, True, WARN),
             ('팀 인건비 제외(사내벤처라 회사 부담으로 가정)·매니저 업무 자동화 100%(매니저 인건비 0)·서버·AI 월 200만 원·가입→계획 30%·유료 광고 비중 50%·제휴처 이용료 없음', 7, False, SUB)]]
    if extra: runs.append([(extra, 7, True, WARN)])
    text(sl, 0.56, y, 8.87, 0.2 * len(runs), '', runs=runs)

def table(sl, x, y, w, h, rows, colw, font=7.5, hdr_fill=DARK, bold_rows=(), shade_rows=(), indent_rows=(), aligns=None, row_h=None, neg_red=False):
    nr, nc = len(rows), len(rows[0])
    gt = sl.shapes.add_table(nr, nc, Inches(x), Inches(y), Inches(w), Inches(h))
    tbl = gt.table
    tblPr = tbl._tbl.tblPr
    for k in ('firstRow', 'bandRow'): tblPr.set(k, '0')
    st = tblPr.find(qn('a:tableStyleId'))
    if st is not None: st.text = '{2D5ABB26-0587-4C30-8999-92F81FD0307C}'  # No Style, No Grid
    for j, cw in enumerate(colw): tbl.columns[j].width = Inches(cw)
    for i in range(nr):
        tbl.rows[i].height = Inches(row_h if row_h else h / nr)
        for j in range(nc):
            c = tbl.cell(i, j); val = rows[i][j]
            c.margin_left = c.margin_right = Inches(0.05); c.margin_top = c.margin_bottom = Inches(0.0)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf = c.text_frame; tf.word_wrap = True
            tf.text = ''
            p = tf.paragraphs[0]
            p.alignment = (aligns[j] if aligns else (PP_ALIGN.LEFT if j == 0 else PP_ALIGN.RIGHT))
            r = p.add_run(); r.text = ('   ' + val) if (i in indent_rows and j == 0) else val
            r.font.name = F; r.font.size = Pt(font)
            if i == 0:
                r.font.bold = True; r.font.color.rgb = WHITE
                c.fill.solid(); c.fill.fore_color.rgb = hdr_fill
            else:
                r.font.bold = i in bold_rows
                r.font.color.rgb = SUB if (i in indent_rows) else INK
                if i in shade_rows: c.fill.solid(); c.fill.fore_color.rgb = LAV
                elif i in bold_rows: c.fill.solid(); c.fill.fore_color.rgb = LIGHT
                else: c.fill.background()
            # 아래 테두리만 얇게
            tcPr = c._tc.get_or_add_tcPr()
            for tag in ('a:lnL', 'a:lnR', 'a:lnT'):
                ln = tcPr.makeelement(qn(tag), {'w': '0'}); ln.append(ln.makeelement(qn('a:noFill'), {})); tcPr.append(ln)
            lb = tcPr.makeelement(qn('a:lnB'), {'w': '6350'})
            sf = lb.makeelement(qn('a:solidFill'), {}); clr = sf.makeelement(qn('a:srgbClr'), {'val': 'D4D4D8'}); sf.append(clr); lb.append(sf)
            tcPr.append(lb)
    return tbl

Y = ['1년 차', '2년 차', '3년 차']
rev, op, cum = g(NOW, '요약!7'), g(NOW, '요약!10'), g(NOW, '요약!12')
opA, cumA = g(A, '요약!10'), g(A, '요약!12')
opB, cumB = g(B, '요약!10'), g(B, '요약!12')
proj = g(NOW, '요약!13'); share = g(NOW, '지표값!23')
u_rev, u_c1, u_cac, u_c2 = g(NOW, '단위당 공헌이익!6'), g(NOW, '단위당 공헌이익!10'), g(NOW, '단위당 공헌이익!11'), g(NOW, '단위당 공헌이익!12')
uA_c1, uA_c2, uA_mgr = g(A, '단위당 공헌이익!10'), g(A, '단위당 공헌이익!12'), g(A, '단위당 공헌이익!9')
pl = {k.split('!')[1]: v for k, v in NOW.items() if k.startswith('손익계산서!')}
brok, com, pfee = g(NOW, '손익계산서!7'), g(NOW, '손익계산서!10'), g(NOW, '손익계산서!13')
ad_ratio, opm = g(NOW, '손익계산서!30'), g(NOW, '손익계산서!27')
CMP_LINE = (f'처음 값(자동화율 0·20·40%, 고정 인력 4·5·6명, 매니저 월 230만 원)이면 영업이익 '
            f'{eok(opA[0])} / {eok(opA[1])} / {eok(opA[2])}억, 3년 누적 {eok(cumA[2])}억')

# ═════ 1. BUSINESS MODEL (발표본 33장 자리) ═════
s = new_slide('BUSINESS MODEL', '고객은 무료, 거래를 받는 업체·판매자가 수수료를 내는 구조',
              '공간 계획은 무료로 주고, 계획에서 나온 서비스·상품 거래에서 수수료로 회수',
              '출처: ROOMOVE 3개년 BM v4(기본 시나리오, 당사 추정). 아마존 제휴 수수료표(가구·주거 3%), 공정위 2025 온라인쇼핑몰 실태조사 실질수수료율 10.0%(아시아경제 2025.12), '
              '화물자동차 운수사업법 개정(2026.8), Updater 제휴처 무료(업체 자료). 수수료율·이용률은 MVP에서 실측할 가정')
# 돈의 흐름
fy = 1.6
box(s, 0.56, fy, 2.3, 0.5, LIGHT)
text(s, 0.56, fy + 0.05, 2.3, 0.22, '고객(이사 예정 가구)', 9.5, True, INK, PP_ALIGN.CENTER)
text(s, 0.56, fy + 0.27, 2.3, 0.2, '이용료 0원 · 계획·조율 무료', 8, True, ACC, PP_ALIGN.CENTER)
text(s, 2.86, fy, 0.5, 0.5, '→', 13, True, ACC, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
box(s, 3.36, fy, 3.0, 0.5, DARK)
text(s, 3.36, fy + 0.05, 3.0, 0.22, 'ROOMOVE 홈매니저', 9.5, True, WHITE, PP_ALIGN.CENTER)
text(s, 3.36, fy + 0.27, 3.0, 0.2, '파악 → 계획 → 거래 → 실행', 8, False, LAV, PP_ALIGN.CENTER)
text(s, 6.36, fy, 0.5, 0.5, '→', 13, True, ACC, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
box(s, 6.86, fy, 2.57, 0.5, ACC)
text(s, 6.86, fy + 0.05, 2.57, 0.22, '업체·판매자', 9.5, True, WHITE, PP_ALIGN.CENTER)
text(s, 6.86, fy + 0.27, 2.57, 0.2, '거래가 생길 때만 수수료', 8, False, LAV, PP_ALIGN.CENTER)
# 수익원 카드 3개
share3 = [brok[2] / rev[2], com[2] / rev[2]]
cards = [('01', '중개 수수료', '청소·시공·이사 업체가 냄',
          ['입주청소 10%', '부분시공·CARE 보수 3%', '이사는 건당 정액 6만 원', '(성과 수수료는 화물법상 위험)'],
          f'{eok(brok[2])}억', f'3년 차 · 매출의 {share3[0]*100:.0f}%'),
         ('02', '커머스 수수료', '가구·가전·리빙 판매자가 냄',
          ['1년 차 제휴 3%', '→ 2년 차 입점 판매 6% → 3년 차 10%', '이사 구매 목록 + 기존 고객 재구매', '(구매 가구 40%, 목록 74만 → 300만 원)'],
          f'{eok(com[2])}억', f'3년 차 · 매출의 {share3[1]*100:.0f}%'),
         ('03', '제휴처 이용료', '건설사·관리회사·중개사',
          ['받지 않음(Updater와 같은 방식)', '입주 지원 채널을 넓히는 것이 먼저', '제휴처 확보비만 비용으로 반영', ''],
          '0원', '3년간 무료')]
cx, cw, gap, cy, ch = 0.56, 2.86, 0.145, 2.26, 1.62
for i, (n, name, payer, lines, big, cap) in enumerate(cards):
    x = cx + i * (cw + gap)
    box(s, x, cy, cw, ch, LIGHT if i < 2 else WHITE, line=None if i < 2 else LINE)
    circle_no(s, x + 0.14, cy + 0.13, n, 0.3, 8)
    text(s, x + 0.54, cy + 0.1, cw - 0.6, 0.22, name, 11, True, INK)
    text(s, x + 0.54, cy + 0.32, cw - 0.6, 0.18, payer, 7.5, True, ACC)
    text(s, x + 0.14, cy + 0.6, cw - 0.28, 0.62, '\n'.join(l for l in lines if l), 7.5, False, SUB)
    text(s, x + 0.14, cy + 1.2, 1.3, 0.34, big, 17, True, INK if i < 2 else MUTE, PP_ALIGN.LEFT, MSO_ANCHOR.BOTTOM)
    text(s, x + 1.35, cy + 1.32, cw - 1.45, 0.2, cap, 7.5, False, SUB, PP_ALIGN.RIGHT, MSO_ANCHOR.BOTTOM)
# 확장 단계 띠: MOVE → 재구매 → CARE
sy = 4.02
text(s, 0.56, sy, 1.25, 0.56, '같은 고객에게\n넓혀 가는 순서', 8.5, True, SUB, PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
steps = [('1년 차 · MOVE', '이사·입주 거래', f'매출 {eok(rev[0])}억', True),
         ('2년 차 · 재구매', '기존 이사 고객 커머스', f'매출 {eok(rev[1])}억', False),
         ('3년 차 · CARE', '욕실·설비 보수 연결', f'매출 {eok(rev[2])}억', False)]
sx, sw = 1.8, 2.55
for i, (h1, h2, h3, first) in enumerate(steps):
    x = sx + i * (sw - 0.02)
    box(s, x, sy, sw + 0.1, 0.56, DARK if i == 2 else LIGHT, MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON)
    c1, c2 = (WHITE, LAV) if i == 2 else (INK, SUB)
    text(s, x + 0.32, sy + 0.06, sw - 0.5, 0.2, h1, 8.5, True, c1)
    text(s, x + 0.32, sy + 0.27, sw - 0.5, 0.2, f'{h2} · {h3}', 7.5, False, c2)
premise(s)

# ═════ 2. UNIT ECONOMICS ═════
s = new_slide('UNIT ECONOMICS', '이사 1건은 처음부터 남고, 유입비까지 빼면 3년 차부터 남음',
              f'1건 매출은 커머스 확대로 {man(u_rev[0])}만 → {man(u_rev[2])}만 원, 유입비는 제휴 채널로 {man(u_cac[0])}만 → {man(u_cac[2])}만 원',
              '출처: ROOMOVE 3개년 BM v4 단위당 공헌이익(기본 시나리오, 당사 추정). 숨고(브레이브모바일)·오늘의집(버킷플레이스) 별도 감사보고서(DART, 2021~2025)로 당사 계산. '
              'ROOMOVE 광고비 ÷ 매출은 손익계산서 기준')
text(s, 0.56, 1.58, 5.3, 0.2, '이사 1건 공헌이익(만 원)', 9, True, SUB)
cd = CategoryChartData(); cd.categories = Y
cd.add_series('① 유입비 빼기 전', [round(v / 10000, 1) for v in u_c1])
cd.add_series('② 유입비 뺀 뒤', [round(v / 10000, 1) for v in u_c2])
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.5), Inches(1.75), Inches(5.4), Inches(1.95), cd)
chart = gf.chart; chart.has_legend = True; chart.legend.position = XL_LEGEND_POSITION.TOP; chart.legend.include_in_layout = False
chart.legend.font.size = Pt(8); chart.legend.font.name = F; chart.legend.font.color.rgb = SUB
chart.font.name = F; chart.font.size = Pt(8)
for ser, col in zip(chart.series, [ACC, DARK]):
    ser.format.fill.solid(); ser.format.fill.fore_color.rgb = col; ser.invert_if_negative = False
    ser.data_labels.show_value = True; ser.data_labels.number_format = '0.0;(0.0)'; ser.data_labels.number_format_is_linked = False
    ser.data_labels.font.size = Pt(8.5); ser.data_labels.font.bold = True; ser.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
plot = chart.plots[0]; plot.gap_width = 80; plot.overlap = -10
va = chart.value_axis; va.visible = False; va.has_major_gridlines = False
ca = chart.category_axis; ca.tick_labels.font.size = Pt(8.5); ca.format.line.color.rgb = LINE
from pptx.enum.chart import XL_TICK_LABEL_POSITION
ca.tick_label_position = XL_TICK_LABEL_POSITION.LOW
rows = [['(만 원/건)'] + Y,
        ['1건 매출'] + [man(v) for v in u_rev],
        ['   매니저비'] + ['0'] * 3,
        ['① 유입비 빼기 전'] + [man(v) for v in u_c1],
        ['   유입비(광고 + 제휴처 확보)'] + [man(v) for v in u_cac],
        ['② 유입비 뺀 뒤'] + [man(v) for v in u_c2]]
table(s, 0.56, 3.72, 5.3, 0.9, rows, [2.3, 1.0, 1.0, 1.0], font=7.5, bold_rows=(3, 5), indent_rows=())
# 오른쪽: 경쟁사 비교
rx = 6.1
text(s, rx, 1.58, 3.33, 0.2, '경쟁사 초기 비교(DART)', 9, True, SUB)
crow = [['', '광고비 ÷ 매출', '영업이익률'],
        ['숨고 2021', '99%', '(66%)'],
        ['숨고 2025', '32%', '25%'],
        ['오늘의집 2021', '42%', '(33%)'],
        ['오늘의집 2024', '10%', '0.2%'],
        ['ROOMOVE 1년 차', pct(ad_ratio[0]), pct(opm[0])],
        ['ROOMOVE 3년 차', pct(ad_ratio[2]), pct(opm[2])]]
table(s, rx, 1.8, 3.33, 1.6, crow, [1.33, 1.0, 1.0], font=7.5, shade_rows=(5, 6), aligns=[PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT])
text(s, rx, 3.45, 3.33, 0.5, '숨고는 광고비가 매출과 비슷한 해(2021)를 지나 8년 차에 흑자, 오늘의집은 10년 차에 첫 흑자. '
     'ROOMOVE 3년 차 흑자는 팀 인건비 제외 전제의 값', 7.5, False, SUB)
box(s, rx, 3.98, 3.33, 0.64, LAV)
text(s, rx + 0.12, 4.02, 3.1, 0.58, '', runs=[
    [('처음 값(매니저 자동화 0·20·40%)이면', 7.5, True, WARN)],
    [(f'① {man(uA_c1[0])} / {man(uA_c1[1])} / {man(uA_c1[2])}만 원', 7.5, True, INK)],
    [(f'② {man(uA_c2[0])} / {man(uA_c2[1])} / {man(uA_c2[2])}만 원 → 3년 차도 손익 0 근처', 7.5, True, INK)]])
premise(s)

# ═════ 3. GROWTH STRATEGY (발표본 34장 자리) ═════
s = new_slide('GROWTH STRATEGY', f'3년 차 매출 {eok(rev[2])}억, 이사 {proj[2]:,.0f}건으로 연간 이사 가구의 {share[2]*100:.2f}%',
              '1단계 MVP에서 1건 손익을 확인한 뒤, 조건을 넘을 때만 다음 단계 예산을 집행',
              '출처: ROOMOVE 3개년 BM v4(기본 시나리오, 당사 추정). 연간 이사 가구 약 351만은 덱 28장 추정(국가데이터처 「2025년 인구주택총조사」, 국토교통부 「2025년도 주거실태조사」). '
              '단계는 덱 32장과 같고 기간·목표 수치는 MVP 결과 이후 확정')
text(s, 0.56, 1.58, 3.9, 0.2, '매출·영업이익(억 원)', 9, True, SUB)
cd = CategoryChartData(); cd.categories = Y
cd.add_series('매출', [round(v, 2) for v in rev]); cd.add_series('영업이익', [round(v, 2) for v in op])
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.5), Inches(1.75), Inches(3.95), Inches(1.95), cd)
chart = gf.chart; chart.has_legend = True; chart.legend.position = XL_LEGEND_POSITION.TOP; chart.legend.include_in_layout = False
chart.legend.font.size = Pt(8); chart.legend.font.name = F; chart.legend.font.color.rgb = SUB; chart.font.name = F; chart.font.size = Pt(8)
for ser, col in zip(chart.series, [ACC, DARK]):
    ser.format.fill.solid(); ser.format.fill.fore_color.rgb = col; ser.invert_if_negative = False
    ser.data_labels.show_value = True; ser.data_labels.number_format = '0.0;(0.0)'; ser.data_labels.number_format_is_linked = False
    ser.data_labels.font.size = Pt(8.5); ser.data_labels.font.bold = True; ser.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
chart.plots[0].gap_width = 70; chart.plots[0].overlap = -10
chart.value_axis.visible = False; chart.value_axis.has_major_gridlines = False
chart.category_axis.tick_labels.font.size = Pt(8.5); chart.category_axis.format.line.color.rgb = LINE
chart.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
krow = [['', *Y],
        ['이사 프로젝트(건)'] + [f'{v:,.0f}' for v in proj],
        ['연간 이사 가구 대비'] + [f'{v*100:.3f}%' if v * 100 < 0.1 else f'{v*100:.2f}%' for v in share],
        ['누적 영업손익(억 원)'] + [eok(v) for v in cum]]
table(s, 0.56, 3.76, 3.9, 0.72, krow, [1.5, 0.8, 0.8, 0.8], font=7.5)
# 오른쪽 단계
stg = [('1단계', '이사·입주 MVP', '1년 차',
        '10~15가구 수동·반자동 운영 → 하반기 출시, 직접 유입',
        '유료 거래 발생, 구매 고객당 공헌이익 양(+)'),
       ('2단계', '거주 중 수요 검증', '2년 차',
        '기존 이사 고객 재구매, 제휴 채널 30%, 입점 판매 6%',
        '신규 고객 확보 비용과 거래 전환을 확인'),
       ('3단계', '공급·자동화 확대', '3년 차',
        '제휴 채널 50%, CARE 보수 연결, 입점 판매 10%, 반복 업무 자동화',
        '반복 수요와 방문 원가를 확인한 뒤 4단계 결정')]
rx, rw = 4.7, 4.73
text(s, rx, 1.58, 2.0, 0.2, '단계별 할 일과 넘어갈 조건', 9, True, SUB)
for i, (st, nm, yr, todo, cond) in enumerate(stg):
    y = 1.82 + i * 0.93
    box(s, rx, y, 0.95, 0.84, ACC if i == 0 else DARK)
    text(s, rx, y + 0.12, 0.95, 0.2, st, 8, True, LAV, PP_ALIGN.CENTER)
    text(s, rx, y + 0.32, 0.95, 0.4, f'{yr}', 10, True, WHITE, PP_ALIGN.CENTER)
    box(s, rx + 1.0, y, rw - 1.0, 0.84, LIGHT)
    text(s, rx + 1.12, y + 0.07, rw - 1.2, 0.2, nm, 9.5, True, INK)
    text(s, rx + 1.12, y + 0.29, rw - 1.2, 0.2, '할 일  ' + todo, 7.5, False, SUB)
    text(s, rx + 1.12, y + 0.55, rw - 1.2, 0.2, '', runs=[[('넘어갈 조건  ', 7.5, True, ACC), (cond, 7.5, True, INK)]])
premise(s, 4.66, CMP_LINE)

# ═════ 4. 부록: 추정 손익계산서 ═════
s = new_slide('APPENDIX · P&L', '추정 손익계산서: 3년 차 매출 ' + eok(rev[2]) + '억, 영업이익 ' + eok(op[2]) + '억',
              '판매 대금이 아니라 수수료만 매출(순액). 팀 인건비 제외·매니저 자동화 전제의 값',
              '출처: ROOMOVE 3개년 BM v4 손익계산서(기본 시나리오, 당사 추정). 처음 값 비교는 원본을 바꾸지 않고 임시 사본에서 다시 계산. '
              '음수는 괄호. 모든 값은 MVP 결과로 다시 산정')
def r3(k, fn=eok): return [fn(v) if v is not None else '' for v in pl[k][1:4]]
plrows = [['(억 원)'] + Y,
          ['매출액'] + r3('5'),
          ['중개 수수료(이사·CARE)'] + r3('7'),
          ['커머스 수수료(이사 구매 목록·재구매)'] + r3('10'),
          ['제휴처 이용료'] + r3('13'),
          ['매출원가'] + r3('14'),
          ['매니저 인건비'] + r3('15'),
          ['PG 결제 수수료'] + r3('16'),
          ['정산·분쟁 충당·건당 운영비'] + r3('17'),
          ['매출총이익'] + r3('18'),
          ['판관비'] + r3('20'),
          ['광고선전비(고객 유입)'] + r3('21'),
          ['제휴처 확보비'] + r3('22'),
          ['고정 인건비'] + r3('23'),
          ['서버·법무·사무·AI'] + r3('24'),
          ['초기 개발비'] + r3('25'),
          ['영업이익'] + r3('26'),
          ['OPM'] + r3('27', lambda v: pct(v)),
          ['누적 영업손익'] + r3('28')]
table(s, 0.56, 1.58, 5.55, 3.04, plrows, [2.7, 0.95, 0.95, 0.95], font=7.5,
      bold_rows=(1, 5, 9, 10), shade_rows=(16,), indent_rows=(2, 3, 4, 6, 7, 8, 11, 12, 13, 14, 15))
rx = 6.35; rw = 3.08
text(s, rx, 1.58, rw, 0.2, '전제를 바꾸면: 영업이익(억 원)', 9, True, SUB)
cmp = [['', *Y, '누적'],
       ['지금 값'] + [eok(v) for v in op] + [eok(cum[2])],
       ['인건비 처음 값'] + [eok(v) for v in opA] + [eok(cumA[2])],
       ['6개 모두 처음 값'] + [eok(v) for v in opB] + [eok(cumB[2])]]
table(s, rx, 1.82, rw, 0.88, cmp, [1.08, 0.5, 0.5, 0.5, 0.5], font=7.5, shade_rows=(1,), aligns=[PP_ALIGN.LEFT] + [PP_ALIGN.RIGHT] * 4)
mgrA, fixA = g(A, '손익계산서!15'), g(A, '손익계산서!23')
text(s, rx, 2.8, rw, 1.9, '', runs=[
    [('인건비 처음 값', 7.5, True, INK)],
    [('자동화율 0·20·40%, 고정 인력 4·5·6명(월 550만 원), 매니저 월 230만 원. '
      f'매니저 인건비 {eok(mgrA[0])} / {eok(mgrA[1])} / {eok(mgrA[2])}억, 고정 인건비 {eok(fixA[0])} / {eok(fixA[1])} / {eok(fixA[2])}억이 더해짐', 7, False, SUB)],
    [('', 4, False, SUB)],
    [('6개 모두 처음 값', 7.5, True, INK)],
    [('위에 더해 제휴처 이용료 받음(월 30만 원), 가입→계획 40%, 유료 광고 비중 70%, 서버·AI 월 400만 원. '
      f'매출은 3년 차 {eok(g(B, "요약!7")[2])}억으로 늘지만 영업이익은 비슷', 7, False, SUB)],
    [('', 4, False, SUB)],
    [('→ 흑자 여부는 팀 인건비와 매니저 자동화 전제가 가름', 7.5, True, WARN)]])
premise(s)

# ═════ 5. 부록: 큰 가정과 근거 ═════
s = new_slide('APPENDIX · ASSUMPTIONS', '결과를 크게 움직이는 가정 12개와 근거',
              '영업이익 = 이사 고객 수 × (1건 매출 − 1건 확보 비용 − 1건 처리 비용) − 고정비. 인건비 가정은 따로 비교',
              '출처: ROOMOVE 3개년 BM v4 가정 시트, 「ROOMOVE 큰 가정 5개」·「클릭당 광고비 추정」(2026-11-29). 민감도는 가정 하나를 ±20% 바꿨을 때 3년 차 영업이익 변화로, '
              '자동화율 처음 값 기준(지금 값 기준으로는 다시 재야 함). ★ ±0.9억 이상, ☆ 그 아래')
arows = [['', '가정', '값(기본안)', '근거 성격', '민감도(±억)'],
         ['★', '입점 판매 수수료율', '3% → 6% → 10%', '공식·업체 자료(국내)', '1.25'],
         ['★', '유료 광고 비중(자체 유입 중)', '50% (처음 70%)', '업체 자료(해외)', '1.10'],
         ['★', '유료 방문 1회당 광고비', '2,000원', '팀 추정(추정 범위 500~6,200원)', '1.10'],
         ['★', '방문 수 월 성장률', '8%', '팀 추정(짐싸·청소연구소 참고)', '0.97'],
         ['★', '커머스 구매 가구 비율', '40%', '가정(미국 Porch 설문 47%)', '0.90'],
         ['★', '커머스 구매 목록(가구 1곳)', '74만 → 200만 → 300만 원', '가정(오늘의집 무빙패스 구간 참고)', '0.90'],
         ['☆', '방문 → 회원가입', '6%', '업체 자료(해외, Unbounce)', '0.56'],
         ['☆', '회원가입 → 공간 계획', '30% (처음 40%)', '팀 추정', '0.56'],
         ['☆', '공간 계획 → 거래', '30%', '팀 추정', '0.56'],
         ['☆', '제휴 채널 비중(이사 중)', '0% → 30% → 50%', '가정(확정 제휴 없음)', '0.55'],
         ['☆', '첫 달 방문 수', '3,000회', '팀 추정', '0.50'],
         ['☆', '부분시공·보수 수수료율', '3%', '가정(팀 초안)', '0.46']]
t = table(s, 0.56, 1.58, 8.87, 2.68, arows, [0.3, 2.35, 2.05, 3.17, 1.0], font=7.5,
          aligns=[PP_ALIGN.CENTER, PP_ALIGN.LEFT, PP_ALIGN.LEFT, PP_ALIGN.LEFT, PP_ALIGN.RIGHT])
for i in range(1, len(arows)):
    r = t.cell(i, 0).text_frame.paragraphs[0].runs[0]; r.font.color.rgb = ACC; r.font.bold = True
box(s, 0.56, 4.33, 8.87, 0.33, LAV)
text(s, 0.68, 4.33, 8.65, 0.33, '', anchor=MSO_ANCHOR.MIDDLE, runs=[[
    ('광고 운영 원칙  ', 7.5, True, ACC),
    ("이사업체 핵심 키워드('포장이사·입주청소') 상위 자리는 사지 않고 준비형 키워드와 SNS로 모은다. 상위 자리를 사면 클릭당 약 6,200원으로 오른다", 7.5, False, INK)]])
premise(s)

# ═════ 6. 부록: 경쟁사 비교·규모 점검 ═════
s = new_slide('APPENDIX · BENCHMARK', '3년 차 목표는 경쟁사 초기 경로 안, 흑자 시점은 전제에 달림',
              '성장 속도는 짐싸 수준, 3년 차 규모는 경쟁사 초기보다 작음. 다만 3년 안 흑자는 경쟁사보다 훨씬 빠른 값',
              '출처: 와우테일(2019)·이코노미스트(2023.4)·뉴데일리(2018.1)·벤처스퀘어·파이낸셜뉴스(2022.7) 보도(회사 발표 누적값, 독립 검증 안 됨), 숨고·오늘의집 감사보고서(DART), '
              'Updater 회사 자료, 와이즈앱(비즈워치 2025.10, OpenADS 2026.5), 더팩트(2026.4). ROOMOVE는 BM v4(당사 추정)')
brows = [['회사', '초기 규모', '흑자까지', '처음 고객을 모은 길'],
         ['오늘의집', '커머스 3년 차(2018) 매출 72억', '10년 차(2024)', '사진 커뮤니티 → 사진 속 상품 구매'],
         ['숨고', '2021년 광고비가 매출의 99%', '8년 차(2023)', '광고 + 고수가 견적마다 과금'],
         ['집닥', '3년 차 연 거래액 약 450억, 매출 약 50억', '확인 못 함', '인테리어 견적 중개'],
         ['짐싸', '누적 이사 신청 매년 2배 이상', '확인 못 함', '이사 견적 비교 앱'],
         ['Updater(미국)', '6년간 제휴처 1,000곳 이상', '확인 못 함', '부동산 회사 제휴(B2B2C)'],
         ['ROOMOVE(계획)', f'3년 차 거래액 약 {g(NOW, '지표값!17')[2]:,.0f}억, 매출 {eok(rev[2])}억', '3년 차(지금 값) · 처음 값이면 적자', '1년 차 직접 유입 → 제휴 채널']]
table(s, 0.56, 1.58, 8.87, 1.98, brows, [1.25, 2.85, 2.1, 2.67], font=7.5, shade_rows=(6,),
      aligns=[PP_ALIGN.LEFT] * 4)
text(s, 0.56, 3.66, 4.3, 0.2, '방문 규모 점검(3년 차 연말 월 방문 4만 회)', 8.5, True, SUB)
mau = [('약 1.2%', '오늘의집 MAU 322만(2022.12)'), ('약 5%', '다방 MAU 80만(2026.5)'), ('비슷', '홈닉 사용 세대 약 6만(2026.4)')]
for i, (big, d) in enumerate(mau):
    x = 0.56 + i * 1.45
    text(s, x, 3.86, 1.4, 0.3, big, 14, True, INK)
    text(s, x, 4.18, 1.4, 0.36, d, 7, False, SUB)
box(s, 5.05, 3.66, 4.38, 0.8, LAV)
text(s, 5.17, 3.7, 4.15, 0.84, '', runs=[
    [('점검', 8, True, ACC)],
    [(f'· 이사 {proj[2]:,.0f}건은 연간 이사 가구의 {share[2]*100:.2f}%, 타깃 가구(35.1만)의 {proj[2]/351000*100:.1f}%', 7.5, False, INK)],
    [('· 방문 월 8% 성장은 짐싸(매년 2배+)와 비슷하고 청소연구소(월 20%)보다 느림', 7.5, False, INK)],
    [('· 3년 차 흑자는 경쟁사보다 5~7년 빠름 → 팀 인건비 제외 전제를 함께 밝혀야 함', 7.5, True, WARN)]])
premise(s)

# 원래 덱 장표는 지우고 새 장표만 남긴다(레이아웃·마스터는 유지)
ids = prs.slides._sldIdLst
for sid in list(ids)[:-6]:
    rid = sid.get(qn('r:id')); prs.part.drop_rel(rid); ids.remove(sid)
prs.save(OUT); print('saved', OUT, len(prs.slides))
