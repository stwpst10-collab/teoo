"""ROOMOVE IR 덱 BM 장표를 '표로만 간단히' 만든다 (2026-11-29, 사용자: "PPT 너무 복잡해. 표로만 간단히 정리해줘").
- 장마다 라벨 + 헤드라인 1줄 + 표 1개 + 하단 출처·전제 1줄(BM 장만 표 위 한 줄 추가). 박스·화살표·차트 없음.
- 숫자는 간단판 엑셀 「ROOMOVE 3개년 BM 간단판 2026-11-29.xlsx」 한눈에 시트에서만 읽는다(openpyxl 캐시 값, 지어내지 않음).
  경쟁사 광고비 ÷ 매출·흑자 시점은 이전 장표(build_ir_bm_slides.py)의 DART 감사보고서 값을 그대로 쓴다.
- 기준 덱의 CONTENT 레이아웃을 쓰고 자리표시자 서식은 7쪽에서 복사한다.
- 열린 덱에 Slides.InsertFromFile로 넣으면 옆 장(Simple Light)의 레이아웃을 따라갈 수 있어, 넣은 뒤 CustomLayout을 ROOMOVE CONTENT로 다시 지정하고 출처 자리 위치를 확인한다.
사용: python build_ir_bm_tables.py <기준 덱.pptx> <간단판.xlsx> <출력.pptx>"""
import sys, copy
import openpyxl
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn

SRC, XLSX, OUT = sys.argv[1], sys.argv[2], sys.argv[3]
ws = openpyxl.load_workbook(XLSX, data_only=True)['한눈에']
def row(r): return [ws.cell(r, c).value for c in (4, 5, 6)]

n_move = row(7); move_fee = ws['D8'].value; buy = row(9); basket = row(10); crate = row(11)
cac = row(13); proc = row(14); fixed = row(16); other = row(17)
care_conv, care_fee, care_keep = ws['D20'].value, ws['D21'].value, ws['D23'].value
com1 = row(28); c1, c2 = row(33), row(34)
rev_care = row(42); rev = row(43); acq = row(44); op = row(52); cum = row(54)
rev_move_fee = [n * move_fee for n in n_move]                 # 중개 수수료(원)
rev_com = [n * c for n, c in zip(n_move, com1)]               # 커머스 수수료(원)
EOK = 1e8
# 검산: 네 수익원 합 = 매출
for i in range(3):
    s = (rev_move_fee[i] + rev_com[i]) / EOK + other[i] + rev_care[i]
    assert abs(s - rev[i]) < 1e-6, (i, s, rev[i])

INK = RGBColor(0x11, 0x11, 0x13); SUB = RGBColor(0x6B, 0x6B, 0x70); LIGHT = RGBColor(0xF3, 0xF3, 0xF5)
ACC = RGBColor(0x3D, 0x38, 0xF5); LAV = RGBColor(0xE9, 0xE8, 0xFF); WHITE = RGBColor(0xFF, 0xFF, 0xFF)
DARK = RGBColor(0x2A, 0x2A, 0x2E); WARN = RGBColor(0xC1, 0x3A, 0x13)
F = 'Malgun Gothic'

def eok(x, d=2):
    s = f'{abs(x):,.{d}f}'
    return f'({s})' if x < 0 and round(abs(x), d) != 0 else s
def man(x, d=1):
    v = x / 10000; s = f'{abs(v):,.{d}f}'
    return f'({s})' if v < 0 and round(abs(v), d) != 0 else s
def pct(x): return f'{x*100:.0f}%'

prs = Presentation(SRC)
REF = prs.slides[6]; layout = REF.slide_layout
N0 = len(prs.slides)

def fill_ph(sl, texts):
    for ph in list(sl.placeholders):
        i = ph.placeholder_format.idx
        if i not in texts: continue
        if texts[i] is None:
            ph._element.getparent().remove(ph._element); continue
        ph.text_frame.text = texts[i]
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
    s = prs.slides.add_slide(layout); fill_ph(s, {1: label, 0: title, 2: sub, 3: src}); return s

def border(c, bottom=True):
    tcPr = c._tc.get_or_add_tcPr()
    for tag in ('a:lnL', 'a:lnR', 'a:lnT'):
        ln = tcPr.makeelement(qn(tag), {'w': '0'}); ln.append(ln.makeelement(qn('a:noFill'), {})); tcPr.append(ln)
    lb = tcPr.makeelement(qn('a:lnB'), {'w': '6350' if bottom else '0'})
    if bottom:
        sf = lb.makeelement(qn('a:solidFill'), {}); sf.append(sf.makeelement(qn('a:srgbClr'), {'val': 'D4D4D8'})); lb.append(sf)
    else: lb.append(lb.makeelement(qn('a:noFill'), {}))
    tcPr.append(lb)

def table(sl, y, rows, colw, font=13, row_h=0.46, aligns=None, bold_rows=(), shade_col=None, shade_rows=(), first_bold=True, notes=None):
    """rows: 문자열 또는 [(글, 작은글)] 칸. notes = {(i, j): 작은 주석 줄}"""
    nr, nc = len(rows), len(rows[0])
    x = 0.5625; w = sum(colw)
    gt = sl.shapes.add_table(nr, nc, Inches(x), Inches(y), Inches(w), Inches(row_h * nr))
    tbl = gt.table; tblPr = tbl._tbl.tblPr
    for k in ('firstRow', 'bandRow'): tblPr.set(k, '0')
    st = tblPr.find(qn('a:tableStyleId'))
    if st is not None: st.text = '{2D5ABB26-0587-4C30-8999-92F81FD0307C}'
    for j, cw in enumerate(colw): tbl.columns[j].width = Inches(cw)
    for i in range(nr):
        tbl.rows[i].height = Inches(row_h)
        for j in range(nc):
            c = tbl.cell(i, j)
            c.margin_left = c.margin_right = Inches(0.08); c.margin_top = c.margin_bottom = Inches(0.02)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf = c.text_frame; tf.word_wrap = True; tf.text = ''
            p = tf.paragraphs[0]
            p.alignment = aligns[j] if aligns else (PP_ALIGN.LEFT if j == 0 else PP_ALIGN.RIGHT)
            r = p.add_run(); r.text = rows[i][j]; r.font.name = F
            if i == 0:
                r.font.size = Pt(font - 2); r.font.bold = True; r.font.color.rgb = WHITE
                c.fill.solid(); c.fill.fore_color.rgb = DARK
            else:
                r.font.size = Pt(font); r.font.color.rgb = INK
                r.font.bold = (i in bold_rows) or (j == 0 and first_bold) or (shade_col is not None and j == shade_col)
                if i in shade_rows or (shade_col is not None and j == shade_col):
                    c.fill.solid(); c.fill.fore_color.rgb = LAV
                else: c.fill.background()
            if notes and (i, j) in notes:
                p2 = tf.add_paragraph(); p2.alignment = p.alignment
                r2 = p2.add_run(); r2.text = notes[(i, j)][0]; r2.font.name = F
                r2.font.size = Pt(notes[(i, j)][1]); r2.font.bold = True; r2.font.color.rgb = notes[(i, j)][2]
            border(c, i > 0)
    return tbl

L, R, C = PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.CENTER
PREM = '전제(사용자 시험값): 팀 인건비 제외·매니저 업무 자동화 100%'

# ═════ 본문 1: 비즈니스 모델 ═════
r3 = [rev_move_fee[2] / EOK, rev_com[2] / EOK, rev_care[2], other[2]]
top2 = (r3[0] + r3[1]) / rev[2]
s = new_slide('BUSINESS MODEL', f'3년 차 매출 {eok(rev[2])}억, 중개·커머스 수수료가 {top2*100:.0f}%',
              '고객(이사 예정 가구)은 이용료 0원, 거래가 생길 때 업체·판매자만 수수료를 냄',
              f'출처: ROOMOVE 3개년 BM 간단판(2026-11-29, 당사 추정). 커머스·정기 케어는 2년 차부터. {PREM}')
rows = [['수익원', '누가 내나', '받는 방식', '3년 차 매출(억 원)'],
        ['중개 수수료', '청소·시공·이사 업체', '입주청소 10% · 부분시공 3% · 이사 건당 6만 원', eok(r3[0])],
        ['커머스 수수료', '가구·가전·리빙 판매자', f'구매 금액의 {pct(crate[1])}(2년 차) → {pct(crate[2])}(3년 차)', eok(r3[1])],
        ['정기 케어', '세척·방역 업체', '연 1회 관리 묶음 이용 금액의 10%', eok(r3[2])],
        ['기타', '업체·판매자', '기존 고객 재구매 · CARE 보수 수수료', eok(r3[3])],
        ['합계', '', '', eok(rev[2])]]
table(s, 1.62, rows, [1.6, 2.05, 3.47, 1.75], font=13, row_h=0.52, aligns=[L, L, L, R],
      bold_rows=(5,), shade_rows=(5,),
      notes={(1, 2): ('이사 6만 원은 법 검토 필요(월 제휴비면 건당 3만 원)', 8.5, WARN)})

# ═════ 본문 2: 3개년 계획 ═════
s = new_slide('GROWTH STRATEGY', f'2년간 적자 뒤 3년 차 영업이익 {eok(op[2])}억, 누적 흑자 전환',
              None,
              f'출처: ROOMOVE 3개년 BM 간단판(2026-11-29, 당사 추정). {PREM}. 음수는 괄호')
rows = [['', '1년 차', '2년 차', '3년 차'],
        ['이사 고객 수(건)'] + [f'{v:,.0f}' for v in n_move],
        ['매출(억 원)'] + [eok(v) for v in rev],
        ['영업이익(억 원)'] + [eok(v) for v in op],
        ['누적 영업이익(억 원)'] + [eok(v) for v in cum],
        ['이사 1건 공헌이익 · 유입비 빼기 전(만 원)'] + [man(v) for v in c1],
        ['이사 1건 공헌이익 · 유입비 뺀 뒤(만 원)'] + [man(v) for v in c2]]
table(s, 1.3, rows, [4.37, 1.5, 1.5, 1.5], font=14, row_h=0.5, shade_col=3)

# ═════ 부록 1: 큰 가정 ═════
s = new_slide('APPENDIX · ASSUMPTIONS', '결과를 움직이는 가정 6개와 근거', None,
              f'출처: ROOMOVE 3개년 BM 간단판 한눈에 시트(상세판 v4 기본안에서 환산, 당사 추정). {PREM}')
rows = [['입력', '값', '근거'],
        ['이사 고객 수', ' → '.join(f'{v:,.0f}' for v in n_move) + '건',
         '방문 월 8% 성장 × 가입 6% × 계획 30% × 거래 30%, 2년 차부터 제휴 채널 더함(팀 추정)'],
        ['이사 1건 중개 수수료', f'{man(move_fee)}만 원',
         '입주청소 10% · 부분시공 3% · 이사 제휴 6만 원(업체 자료 + 팀 추정)'],
        ['커머스(2년 차부터)', f'구매 {pct(buy[1])} × {basket[1]/1e4:,.0f}만→{basket[2]/1e4:,.0f}만 원 × {pct(crate[1])}→{pct(crate[2])}',
         '미국 이사 가구 47%가 구매(Porch 설문), 온라인몰 평균 수수료 10.0%(공정위)'],
        ['이사 1건 확보 비용', ' → '.join(man(v) for v in cac) + '만 원',
         '클릭당 2,000원 · 유료 광고 50%, 2년 차부터 제휴 채널로 낮아짐(팀 추정)'],
        ['정기 케어(2년 차부터)', f'전환 {pct(care_conv)} · 1명 연 {care_fee/1e4:.1f}만 원',
         f'에어컨·세탁기 세척·방역 묶음 × 수수료 10%, 연 유지율 {care_keep*100:.1f}%(Frontdoor 공시)'],
        ['처리 비용 · 고정비', f'건당 {proc[0]:,.0f}원 · 연 {fixed[1]:.2f}~{fixed[0]:.2f}억',
         '매니저 자동화 100% · 팀 인건비 0(사용자 시험값), 서버와 AI 월 200만 원']]
table(s, 1.3, rows, [1.95, 2.75, 4.17], font=11, row_h=0.5, aligns=[L, L, L],
      notes={(2, 1): ('법 검토 필요(월 제휴비면 건당 3만 원 → 7.3만 원)', 8, WARN)})

# ═════ 부록 2: 경쟁사 비교 ═════
s = new_slide('APPENDIX · BENCHMARK', '경쟁사는 흑자까지 8~10년, ROOMOVE 계획은 3년 차 흑자', None,
              f'출처: 숨고(브레이브모바일)·오늘의집(버킷플레이스) 감사보고서(DART)로 당사 계산, ROOMOVE는 BM 간단판. {PREM}')
ar = [a / r for a, r in zip(acq, rev)]
rows = [['회사', '광고비 ÷ 매출', '흑자까지 걸린 기간'],
        ['숨고', '99%(2021) → 32%(2025)', '8년 차(2023)'],
        ['오늘의집', '42%(2021) → 10%(2024)', '10년 차(2024)'],
        ['ROOMOVE(계획)', ' → '.join(pct(v) for v in ar) + '(1·2·3년 차)', '3년 차(팀 인건비 제외 전제)']]
table(s, 1.3, rows, [2.2, 3.97, 2.7], font=14, row_h=0.62, aligns=[L, L, L], shade_rows=(3,),
      notes={(3, 1): ('광고 + 제휴처 확보비(유입비) ÷ 매출', 9, SUB)})

# 한글 줄바꿈: 모든 글자에 ko-KR·동아시아 글꼴 지정(단어 중간 끊김 방지)
for sl in list(prs.slides)[N0:]:
    for rPr in sl._element.iter(qn('a:rPr')):
        rPr.set('lang', 'ko-KR'); rPr.set('altLang', 'en-US')
        if rPr.find(qn('a:ea')) is None:
            lat = rPr.find(qn('a:latin'))
            ea = rPr.makeelement(qn('a:ea'), {'typeface': F})
            (lat.addnext(ea) if lat is not None else rPr.append(ea))

# 기존 장 제거, 새 4장만 남김
ids = prs.slides._sldIdLst
for sid in list(ids)[:N0]:
    prs.part.drop_rel(sid.get(qn('r:id'))); ids.remove(sid)
prs.save(OUT); print('saved', OUT, len(prs.slides))
