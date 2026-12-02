"""ROOMOVE IR 덱 v3 빌더 (2026-12-02 시작). v2 덱을 서식 원본으로만 쓰고, 장표는 처음부터 새로 짠다.
- 표지(v2 2쪽)만 남기고 v2 장은 모두 지운 뒤, PARTS에 적힌 순서대로 장을 붙인다.
- 2부·3부는 part2(), part3() 함수를 만들어 PARTS에 더하면 같은 파일로 다시 빌드된다.
- 팀 톤: CONTENT 레이아웃(라벨·제목·부제·출처 자리표시자), 서식은 v2 COMPETITION 장(7쪽)에서 복사.
사용: python build_ir_deck_v3.py [원본 v2.pptx] [출력 v3.pptx]"""
import sys, copy, os, subprocess
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
OUTDIR = os.path.join(HERE, '..', '산출물')
SRC = sys.argv[1] if len(sys.argv) > 1 else os.path.join(OUTDIR, 'ROOMOVE IR 덱 2026-11-29 v2.pptx')
OUT = sys.argv[2] if len(sys.argv) > 2 else os.path.join(OUTDIR, 'ROOMOVE IR 덱 2026-12-02 v3.pptx')

INK = RGBColor(0x11, 0x11, 0x13); SUB = RGBColor(0x6B, 0x6B, 0x70); MUTE = RGBColor(0x9A, 0x9A, 0xA1)
LIGHT = RGBColor(0xF3, 0xF3, 0xF5); LINE = RGBColor(0xD4, 0xD4, 0xD8); ACC = RGBColor(0x3D, 0x38, 0xF5)
LAV = RGBColor(0xE9, 0xE8, 0xFF); DARK = RGBColor(0x2A, 0x2A, 0x2E); WHITE = RGBColor(0xFF, 0xFF, 0xFF)
GREY1 = RGBColor(0xBD, 0xBD, 0xBD); GREY2 = RGBColor(0x9E, 0x9E, 0x9E)
F = 'Malgun Gothic'

prs = Presentation(SRC)
_slides = list(prs.slides)
COVER, DIVIDER, REF = _slides[1], _slides[2], _slides[6]
LAYOUT = REF.slide_layout                                    # CONTENT
DEF_LAYOUT = DIVIDER.slide_layout                            # DEFAULT
# 자리표시자 서식(문단·글자)을 미리 복사해 둔다(원본 장은 곧 지움)
PH_FMT = {}
for ph in REF.placeholders:
    rp = ph.text_frame.paragraphs[0]
    PH_FMT[ph.placeholder_format.idx] = (copy.deepcopy(rp._p.pPr) if rp._p.pPr is not None else None,
                                         copy.deepcopy(rp.runs[0]._r.rPr) if rp.runs and rp.runs[0]._r.rPr is not None else None)
DIV_SHAPES = [copy.deepcopy(sh._element) for sh in DIVIDER.shapes]
DIV_BG = DIVIDER._element.cSld.find(qn('p:bg'))
DIV_BG = copy.deepcopy(DIV_BG) if DIV_BG is not None else None

# v2 장 정리: 표지만 남김
ids = prs.slides._sldIdLst
for sid in list(ids):
    if prs.slides.get(int(sid.get('id'))) is COVER: continue
    prs.part.drop_rel(sid.rId); ids.remove(sid)


# ── 헬퍼 ──
def set_text(shape, t):
    """기존 도형 서식은 두고 글자만 바꿈(첫 문단·첫 글자 서식 유지)."""
    tf = shape.text_frame; p0 = tf.paragraphs[0]
    for p in tf.paragraphs[1:]: p._p.getparent().remove(p._p)
    for r in p0.runs[1:]: r._r.getparent().remove(r._r)
    p0.runs[0].text = t


def text(sl, x, y, w, h, t, size=11, bold=False, color=INK, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, spacing=None):
    tb = sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)); tf = tb.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0; tf.word_wrap = True; tf.vertical_anchor = anchor
    for i, line in enumerate(t.split('\n')):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph(); para.alignment = align
        if spacing: para.line_spacing = spacing
        r = para.add_run(); r.text = line; r.font.size = Pt(size); r.font.bold = bold; r.font.color.rgb = color; r.font.name = F
    return tb


def noshadow(shape):
    spPr = shape._element.spPr
    if spPr.find(qn('a:effectLst')) is None: spPr.append(spPr.makeelement(qn('a:effectLst'), {}))


def box(sl, x, y, w, h, fill, shape=MSO_SHAPE.RECTANGLE, line=None, dash=False):
    s = sl.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is None: s.fill.background()
    else: s.fill.solid(); s.fill.fore_color.rgb = fill
    if line:
        s.line.color.rgb = line; s.line.width = Pt(0.75)
        if dash: s.line.dash_style = 4
    else: s.line.fill.background()
    noshadow(s)
    return s


def line(sl, x1, y1, x2, y2, color=LINE, w=0.75):
    ln = sl.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2), Inches(y2)); ln.line.color.rgb = color; ln.line.width = Pt(w); noshadow(ln)
    return ln


def circle_no(sl, x, y, n, d=0.3, size=8.5):
    box(sl, x, y, d, d, ACC, MSO_SHAPE.OVAL)
    text(sl, x, y, d, d, n, size, True, WHITE, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)


def content(label, title, sub, src):
    sl = prs.slides.add_slide(LAYOUT)
    for ph in list(sl.placeholders):
        i = ph.placeholder_format.idx
        t = {1: label, 0: title, 2: sub, 3: src}.get(i)
        if t is None:
            if i != 12: ph._element.getparent().remove(ph._element)
            continue
        ph.text_frame.text = t
        ppr, rpr = PH_FMT.get(i, (None, None)); para = ph.text_frame.paragraphs[0]
        if ppr is not None:
            if para._p.pPr is not None: para._p.remove(para._p.pPr)
            para._p.insert(0, copy.deepcopy(ppr))
        if rpr is not None and para.runs:
            r = para.runs[0]._r
            if r.rPr is not None: r.remove(r.rPr)
            r.insert(0, copy.deepcopy(rpr))
    return sl


def divider(label, title, sub):
    sl = prs.slides.add_slide(DEF_LAYOUT)
    if DIV_BG is not None: sl._element.cSld.insert(0, copy.deepcopy(DIV_BG))
    for el in DIV_SHAPES: sl.shapes._spTree.append(copy.deepcopy(el))
    shs = list(sl.shapes)
    set_text(shs[1], label); set_text(shs[2], title); set_text(shs[3], sub)
    return sl


def cover():
    shs = list(COVER.shapes)
    for sh in shs:
        if sh.has_text_frame and sh.text_frame.text.startswith('CJ 사내벤처'):
            set_text(sh, 'CJ 사내벤처 IR Deck · V3')


# ════════════════════════ 1부: 큰 시장 → 빈 공간 → 이사로 진입 ════════════════════════
def part1():
    cover()
    divider('01 · MARKET', '집을 둘러싼 큰 시장, 그 안의 빈 공간', '어디가 크고, 어디가 비어 있고, 왜 이사부터 들어가는가')

    # ── 1-1 큰 시장: 주거 생애 전체 ──
    s = content('MARKET', '이사 하나가 아니라, 사는 내내 이어지는 주거 시장',
                '집을 구하고, 옮기고, 채우고, 고치고, 다시 옮기기까지 단계마다 거래와 지출이 따로 생기는 시장',
                '출처: 국토교통부 주택통계(2025.12, 전월세는 갱신 포함), 국가데이터처 국내인구이동통계·온라인쇼핑동향(2025 잠정, 온라인만), 한국건설산업연구원 전망(2020 발표) 인용 보도, '
                'LG전자 실적 발표(2026.1), 국토교통부 「2025년도 주거실태조사」. 단계별 숫자는 기준(건·명·원)이 달라 더하지 않음')
    cols = [('구하기', '351.8만 건', '주택 매매 72.6만\n+ 전월세 279.2만 계약(2025)', '중개 · 대출 · 등기 · 전입'),
            ('옮기기', '611.8만 명', '국내 이동자(2025)\n이동 이유 1위는 주택(33.7%)', '이사 · 입주청소 · 인터넷'),
            ('채우기', '21.8조 원', '온라인 가구 5.53조\n+ 가전·전자 16.27조(2025)', '가구 · 가전 · 리빙\n배송·설치'),
            ('고치고 맡기기', '13.8조 원', '리모델링 인테리어 유지·보수\n(2025 전망치)\n+ LG 가전 구독 2조 원 이상', '부분 시공 · 수리\n청소 · 구독'),
            ('다시 옮기기', '31.2%', '지금 집에 산 지 2년 이내 가구\n평균 거주 임차 3.7년\n자가 11.5년', '다음 집 구하기로 다시 시작')]
    x0, gap = 0.56, 0.07; w = (8.87 - gap * 4) / 5
    for i, (st, big, desc, what) in enumerate(cols):
        x = x0 + i * (w + gap)
        shp = MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON
        box(s, x, 1.62, w + 0.1, 0.4, DARK if i == 1 else LIGHT, shp)
        text(s, x + 0.12, 1.62, w - 0.1, 0.4, st, 10.5, True, WHITE if i == 1 else INK, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
        box(s, x, 2.12, w, 2.08, LIGHT)
        text(s, x + 0.12, 2.22, w - 0.2, 0.18, '규모', 7.5, True, MUTE)
        text(s, x + 0.12, 2.4, w - 0.2, 0.42, big, 19, True, INK)
        text(s, x + 0.12, 2.86, w - 0.2, 0.6, desc, 7.5, False, SUB, spacing=1.05)
        line(s, x + 0.12, 3.55, x + w - 0.12, 3.55)
        text(s, x + 0.12, 3.62, w - 0.2, 0.18, '오가는 거래', 7.5, True, MUTE)
        text(s, x + 0.12, 3.8, w - 0.2, 0.36, what, 8.5, True, ACC)
    box(s, 0.56, 4.32, 8.87, 0.4, ACC)
    text(s, 0.56, 4.32, 8.87, 0.4, '이사는 이 생애 안에서 거치는 한 단계, 시장은 한 가구가 집에 사는 전 기간', 10.5, True, WHITE, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)

    # ── 1-2 돈의 이동: 물건 → 맡기는 서비스 ──
    s = content('MARKET', '물건 판매는 멈추고, 맡기는 서비스로 커지는 주거 시장',
                '같은 4년 동안 가구 구매·이사 물량·전통 강자는 제자리이거나 줄고, 서비스 연결 플랫폼은 3~5배로 성장',
                '출처: 브레이브모바일(숨고)·버킷플레이스(오늘의집, 별도)·한샘(연결, 2025 잠정) 감사보고서·공시(DART), 국가데이터처 「온라인쇼핑동향」(가구, 2025 잠정)·국내인구이동통계, '
                'LG전자 실적 발표(구독, 2024는 증가율 기준), 삼성전자 발표(SmartThings 등록 기준), 디지털데일리(2026.1, 청소연구소 발표). 변화율은 당사 계산')
    text(s, 0.56, 1.62, 4.2, 0.22, '2021 → 2025 변화', 10, True, SUB)
    bars = [('숨고 매출', 374.2, '서비스 연결'), ('오늘의집 매출', 173.4, '공간 제안·커머스'),
            ('온라인 가구 거래액', 2.5, '물건 판매'), ('국내 이동자 수', -15.2, '이사 물량'), ('한샘 매출', -21.8, '전통 가구 강자')]
    ax, scale = 2.35, 1.75 / 374.2
    line(s, ax, 1.92, ax, 4.3, LINE, 1)
    for i, (nm, v, tag) in enumerate(bars):
        y = 1.98 + i * 0.46
        text(s, 0.56, y, 1.65, 0.2, nm, 9.5, True, INK, PP_ALIGN.RIGHT)
        text(s, 0.56, y + 0.19, 1.65, 0.16, tag, 7, False, MUTE, PP_ALIGN.RIGHT)
        L = max(abs(v) * scale, 0.04)
        if v >= 0:
            box(s, ax, y + 0.04, L, 0.28, ACC)
            text(s, ax + L + 0.06, y + 0.04, 1.0, 0.28, f'+{v:.1f}%', 11, True, ACC, anchor=MSO_ANCHOR.MIDDLE)
        else:
            box(s, ax - L, y + 0.04, L, 0.28, GREY2)
            text(s, ax + 0.08, y + 0.04, 1.0, 0.28, f'−{abs(v):.1f}%', 11, True, SUB, anchor=MSO_ANCHOR.MIDDLE)
    # 오른쪽: 커지는 쪽
    rx, rw = 5.0, 4.43
    text(s, rx, 1.62, rw, 0.22, '커지는 쪽: 맡기고, 관리받고, 집을 데이터로 아는 서비스', 10, True, SUB)
    grow = [('LG 가전 구독 국내 매출', '1.6조 → 2조 원+', "'24 → '25 · 정기 관리·A/S 포함"),
            ('삼성 SmartThings 전 세계 이용자', '1.2억 → 4.3억 명', "'20 → '25.12 · 집 데이터가 쌓이는 앱"),
            ('청소연구소 매니저 수', '2.2배', "'22 → '26.1 · 집안일을 맡기는 소비")]
    for i, (k, big, d) in enumerate(grow):
        y = 1.95 + i * 0.78
        box(s, rx, y, rw, 0.68, LIGHT)
        text(s, rx + 0.16, y + 0.1, 2.3, 0.2, k, 9, True, INK)
        text(s, rx + 0.16, y + 0.36, 2.4, 0.2, d, 7.5, False, SUB)
        text(s, rx + 2.4, y + 0.1, rw - 2.55, 0.5, big, 16, True, ACC, PP_ALIGN.RIGHT, MSO_ANCHOR.MIDDLE)
    box(s, 0.56, 4.4, 8.87, 0.38, ACC)
    text(s, 0.56, 4.4, 8.87, 0.38, '같은 집에 쓰는 돈이 ‘물건’에서 ‘맡기고 관리받는 서비스’로 옮겨 가는 중', 10.5, True, WHITE, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)

    # ── 1-3 업계 강자도 '집 전체'로 ──
    s = content('MARKET', '본업에서 출발해 ‘집 전체’로 넓히는 업계 강자들',
                '인테리어·가구·건설·가전·부동산 강자 모두 판매 다음 단계인 시공·관리·입주 서비스로 영역을 넓히는 중',
                '출처: 버킷플레이스·직방 감사보고서(DART), 삼성물산·LG전자 발표, 바이라인네트워크(2026.10)·지디넷(2026.7)·CEO스코어데일리(2025.9·2026.11)·쿠키뉴스(2026.6)·'
                '한국경제(2026.5·7)·머니투데이(2026.8)·토요경제(2026.11)·뉴데일리(2026.1)·아시아경제(2025.5). 회사 묶음은 당사 정리')
    text(s, 0.56, 1.58, 1.6, 0.2, '회사 · 원래 본업', 8, True, MUTE)
    text(s, 2.26, 1.58, 6.0, 0.2, '넓힌 영역 (시점순, 파랑 = 가장 최근)', 8, True, MUTE)
    rows = [('오늘의집', '인테리어 커머스', ["'19  시공 중개", "'22.1  이사 견적 연결", "'25.9  직영 부분 시공", "'26.10  이사 고객 멤버십"]),
            ('한샘', '가구·부엌 판매', ["'19~  리하우스 시공", "'25.9  A/S 본사 직영", "'26.6  상담~시공~AS 한 앱", "'26.7  홈닉 제휴"]),
            ('삼성물산 홈닉', '아파트 시공', ["'23.8  입주민 앱", "'24.12  타사 단지 도입", "'26.5  입주 전 서비스", "'26.8  입주 후 생활"]),
            ('LG전자', '가전 제조·판매', ["'23.7  가전 구독·관리", "'24.8  3D 홈뷰 평면도", "'24.12  외부 연결 개방"]),
            ('직방', '매물 정보', ["'18.4  시세 정보 인수", "'21.6  아파트 중개", "'22.7  스마트홈 기기 인수"])]
    cw, cg = 1.74, 0.05
    for i, (co, core, steps) in enumerate(rows):
        y = 1.82 + i * 0.5
        box(s, 0.56, y, 1.6, 0.43, DARK)
        text(s, 0.68, y + 0.05, 1.45, 0.2, co, 9.5, True, WHITE)
        text(s, 0.68, y + 0.25, 1.45, 0.16, core, 7, False, GREY1)
        for j, st in enumerate(steps):
            x = 2.26 + j * (cw + cg)
            last = j == len(steps) - 1
            box(s, x, y, cw, 0.43, ACC if last else LIGHT)
            text(s, x + 0.1, y, cw - 0.15, 0.43, st, 8.5, True, WHITE if last else INK, anchor=MSO_ANCHOR.MIDDLE)
    box(s, 0.56, 4.4, 8.87, 0.38, LAV)
    text(s, 0.7, 4.4, 8.6, 0.38, '공통점: 모두 자기 상품·자기 단지·자기 고객에서 출발해 넓힘 → 어디서 샀든 집 전체를 맡는 자리는 아직 비어 있음',
         9.5, True, ACC, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)

    # ── 1-4 빈 공간: 경쟁 구도 ──
    s = content('COMPETITION', '단계마다 강자는 있지만, 업종 사이를 잇는 자리는 빈 공간',
                '견적 연결은 이미 빼곡하고, 일정을 직접 맡는 곳은 자기 상품·자기 시공 안에 머무는 구도',
                '출처: 각 사 감사보고서(DART, 2025 매출. 오늘의집·숨고·아정당·영구크린 별도), 앱 소개·언론 보도(2026.11), 한국소비자원 피해구제 자료, 국토교통부 부동산거래 전자계약시스템, '
                '국가법령정보센터(부동산등기 특별조치법 제2조, 주민등록법 제16조), 삼성물산 보도자료(2026.11). 위치는 공개 자료 기준 당사 판단')
    mx, my, mw, mh = 0.95, 1.62, 4.9, 2.75
    qw, qh, g = (mw - 0.06) / 2, (mh - 0.06) / 2, 0.06
    text(s, 0.56, my, 0.32, mh, '일정 책임', 8, True, MUTE, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    text(s, 0.56, my, 0.32, 0.3, '직접\n조율', 7, False, MUTE, PP_ALIGN.CENTER)
    text(s, 0.56, my + mh - 0.3, 0.32, 0.3, '견적\n연결', 7, False, MUTE, PP_ALIGN.CENTER)
    text(s, mx, my + mh + 0.05, mw, 0.18, '맡는 범위   한 업종  →  여러 업종·주거 단계 전체', 8, True, MUTE, PP_ALIGN.CENTER)
    quads = [(0, 0, '자기 일만 직접 관리', '자사 상품·자사 시공·제휴 단지 안의 일정',
              ['한샘 리하우스 · 1조 7,445억', '오늘의집 직영 시공·지정일 배송', '홈닉 · 제휴 신축 단지', '삼성 인테리어핏 · 자사 가전']),
             (0, 1, '한 업종 연결', '이사·시공 견적 연결',
              ['짐싸 · 이사타임', '집닥 · 인테리어 견적', '영구크린 · 이사 가맹 205억']),
             (1, 1, '여러 업종 연결', '이미 많음',
              ['오늘의집 견적 · 3,216억', '아정당 · 2,196억', '숨고 · 720억', '미소 · 생활서비스'])]
    for cx, cy, h1, h2, items in quads:
        x = mx + cx * (qw + g); y = my + cy * (qh + g)
        box(s, x, y, qw, qh, LIGHT)
        text(s, x + 0.12, y + 0.08, qw - 0.2, 0.2, h1, 9.5, True, INK)
        text(s, x + 0.12, y + 0.28, qw - 0.2, 0.16, h2, 7, False, SUB)
        for k, it in enumerate(items):
            yy = y + 0.5 + k * 0.2
            text(s, x + 0.12, yy, qw - 0.2, 0.18, '· ' + it, 7.5, False, INK)
    x = mx + qw + g; y = my
    box(s, x, y, qw, qh, ACC)
    text(s, x + 0.12, y + 0.08, qw - 0.2, 0.2, '빈 공간', 9.5, True, LAV)
    text(s, x + 0.12, y + 0.32, qw - 0.2, 0.5, '어디서 샀든 여러 업종 일정을\n맞추고 다시 조정하는 자리', 9.5, True, WHITE)
    text(s, x + 0.12, y + 0.92, qw - 0.2, 0.2, '공개 자료로 확인된 곳 없음', 7.5, False, LAV)
    # 오른쪽: 비어 있는 세 자리
    rx, rw = 6.05, 3.38
    text(s, rx, 1.62, rw, 0.2, '구체적으로 비어 있는 세 자리', 10, True, SUB)
    gaps = [('01', '업종 사이 일정 재조정', '인테리어 피해 25.2%가 공사 기간 미준수 등\n가구 배송 피해 26.4%가 지연·미배송'),
            ('02', '계약 뒤 절차의 이음새', '등기 60일·전입 14일, 기한이 입주일에 맞물림\n전자계약 시스템도 등기·전입·대출은 바깥 링크'),
            ('03', '기존 주택·타사 단지', '홈닉은 제휴 건설사 신축 단지 중심\n기존 주택 매매·전월세 고객은 비어 있음')]
    for i, (n, k, d) in enumerate(gaps):
        y = 1.92 + i * 0.84
        box(s, rx, y, rw, 0.76, LIGHT)
        circle_no(s, rx + 0.12, y + 0.1, n, 0.28, 8)
        text(s, rx + 0.5, y + 0.1, rw - 0.6, 0.24, k, 10, True, INK, anchor=MSO_ANCHOR.MIDDLE)
        text(s, rx + 0.5, y + 0.36, rw - 0.6, 0.38, d, 7.5, False, SUB, spacing=1.0)

    # ── 1-5 빈 공간을 고객 고민으로 확인 ──
    s = content('PROBLEM', '판단·조합·실행은 아직 고객 몫으로 남은 주거 고민',
                '주거 생애 단계마다 고민은 크게 남아 있고, 시장이 해 주는 일과 고객이 직접 하는 일 사이가 벌어져 있음',
                '출처: 87.6%·80.9%·65.7% 엠브레인 이사 인식 조사(2019.12, 이사 경험자 1,000명), 42.4% 한국주거학회 논문 설문(2026, 중복응답), 81.5% 엠브레인 홈인테리어 인식 조사(2025, 1,000명). '
                '아래 판단·조합·실행 구분은 당사 정리')
    pains = [('집 구하기', '87.6%', '“조건을 다 갖춘 집은\n찾기 매우 어렵다”'),
             ('이사·입주', '80.9%', '“이사 준비 과정이\n복잡하고 어렵다”'),
             ('짐이 늘 때', '42.4%', '지금 집의 불편한 점\n‘수납 부족’'),
             ('바꾸고 싶을 때', '81.5%', '“나만을 위한 공간을\n만들고 싶다”'),
             ('다음 이사', '65.7%', '“다른 집·지역으로\n다시 이사할 것”')]
    gap = 0.07; w = (8.87 - gap * 4) / 5
    for i, (st, big, q) in enumerate(pains):
        x = 0.56 + i * (w + gap)
        hi = i == 1
        box(s, x, 1.6, w, 1.36, DARK if hi else LIGHT)
        text(s, x + 0.12, 1.68, w - 0.2, 0.2, st, 8.5, True, GREY1 if hi else SUB)
        text(s, x + 0.12, 1.9, w - 0.2, 0.42, big, 20, True, WHITE if hi else INK)
        text(s, x + 0.12, 2.4, w - 0.2, 0.5, q, 8, False, WHITE if hi else SUB, spacing=1.05)
    text(s, 0.56, 3.07, 8.87, 0.2, '시장이 해 주는 일  →  고객에게 남은 일', 9.5, True, SUB)
    rows = [('판단', '공간을 보여 주고 상품을 추천', '무엇을 유지·교체·맡길지 판단'),
            ('조합', '상품·업체는 넘치게 많음', '우리 집에 맞는 조합을 직접 확인'),
            ('실행', '업체마다 따로 견적·예약', '작업 순서와 일정을 직접 조율')]
    w3 = (8.87 - 0.14) / 3
    for i, (k, frm, to) in enumerate(rows):
        x = 0.56 + i * (w3 + 0.07)
        box(s, x, 3.33, 0.62, 1.0, DARK)
        text(s, x, 3.33, 0.62, 1.0, k, 12, True, WHITE, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
        box(s, x + 0.66, 3.33, w3 - 0.66, 0.46, LIGHT)
        text(s, x + 0.78, 3.33, w3 - 0.85, 0.46, frm, 8.5, True, SUB, anchor=MSO_ANCHOR.MIDDLE)
        box(s, x + 0.66, 3.83, w3 - 0.66, 0.5, ACC)
        text(s, x + 0.78, 3.83, w3 - 0.85, 0.5, '→ ' + to, 9, True, WHITE, anchor=MSO_ANCHOR.MIDDLE)
    text(s, 0.56, 4.44, 8.87, 0.3, '판단부터 실행까지 한 번에 맡을 곳이 필요', 11, True, INK, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)

    # ── 1-6 왜 이사인가 ①: 몰린다 ──
    s = content('MARKET ENTRY', '지출과 일정이 입주일 전후로 한꺼번에 몰리는 이사·입주',
                '빈 공간 중 고객 고민과 결정이 가장 짧은 기간에 겹치는 지점이 이사·입주',
                '개념도(실측 소비 패턴 아님). 출처: 엠브레인 이사 인식 조사(2019.12), NAHB(2026.8, 미국 소비자지출조사 2020~2023, 단독주택 자가 구매자만), '
                '부동산등기 특별조치법 제2조·주민등록법 제16조, 버킷플레이스 발표(2026.10.14 보도). 국내 이사 가구 지출은 직접 측정 필요')
    tx, tw = 0.56, 5.6
    ticks = ['3개월 전', '2개월 전', '1개월 전', '입주일', '입주 후']
    step = (tw - 0.9) / 4
    def px(t): return tx + 0.45 + t * step
    line(s, tx, 1.98, tx + tw, 1.98, LINE, 1)
    for i, tk in enumerate(ticks):
        c = ACC if tk == '입주일' else SUB
        box(s, px(i) - 0.05, 1.93, 0.1, 0.1, c, MSO_SHAPE.OVAL)
        text(s, px(i) - 0.5, 1.64, 1.0, 0.2, tk, 8.5, True, c, PP_ALIGN.CENTER)
    line(s, px(3), 2.05, px(3), 4.3, ACC, 1)
    gantt = [('공간 계획·구매 결정', 0, 2, DARK, 'R'), ('부분 시공', 1, 2.6, GREY2, 'L'), ('가구·가전·리빙 구매', 1, 3.6, GREY2, 'L'),
             ('입주청소', 2.7, 3, GREY2, 'L'), ('이사', 2.9, 3.1, ACC, 'R'), ('배송·설치', 3, 3.8, GREY2, 'L'), ('등기 60일 · 전입 14일', 3, 4, LINE, 'L')]
    for i, (nm, a, b, c, side) in enumerate(gantt):
        y = 2.14 + i * 0.31
        x1, x2 = px(a), px(b)
        box(s, x1, y, max(x2 - x1, 0.12), 0.24, c)
        lab_x = x2 + 0.06 if side == 'R' else x1 - 1.66
        al = PP_ALIGN.LEFT if side == 'R' else PP_ALIGN.RIGHT
        text(s, lab_x, y, 1.6, 0.24, nm, 8, True, INK, al, MSO_ANCHOR.MIDDLE)
    rx, rw = 6.4, 3.03
    text(s, rx, 1.62, rw, 0.2, '이사·입주에 몰리는 것', 10, True, SUB)
    ev = [('80.9%', '“이사 준비 과정이 복잡하고 어렵다”', '이사 경험자 1,000명, 국내'),
          ('약 2배', '이사 첫해 가구·가전·수리 지출', '미국 기존 주택 구매자, 이사 안 한 자가 대비'),
          ('60일·14일', '잔금 뒤 등기, 전입 뒤 신고 기한', '법정 절차가 입주일에 맞물림')]
    for i, (big, k, d) in enumerate(ev):
        y = 1.92 + i * 0.76
        box(s, rx, y, rw, 0.68, LIGHT)
        text(s, rx + 0.14, y + 0.06, rw - 0.25, 0.32, big, 16, True, INK)
        text(s, rx + 0.14, y + 0.36, rw - 0.25, 0.16, k, 7.5, True, INK)
        text(s, rx + 0.14, y + 0.51, rw - 0.25, 0.15, d, 6.5, False, MUTE)
    box(s, 0.56, 4.4, 8.87, 0.38, LAV)
    text(s, 0.7, 4.4, 8.6, 0.38, '시장 신호  오늘의집은 2026년 10월, 이사 시기에 구매가 몰리는 패턴을 반영해 이사 고객 전용 멤버십 ‘무빙패스’ 출시',
         9, True, ACC, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)

    # ── 1-7 왜 이사인가 ②: 입구 ──
    s = content('MARKET ENTRY', '이사는 끝이 아니라, 주거 생애로 들어가는 입구',
                '이사 때 받은 새 집 평면·보유 가구·가전 정보가 이후 공간 개선, 관리, 다음 이사로 이어지는 구조',
                '출처: 국가데이터처 「2025년 인구주택총조사」(2026.7.28 발표), 국토교통부 「2025년도 주거실태조사」(2026.11.17 발표), 한국주거학회 논문 설문(2026), 엠브레인(2019.12), '
                'KE Holdings 2025 연간실적. 연간 이사 가구는 당사 추정(일반가구 × 2년 이내 이사 31.2% ÷ 2). 단계 사이 이어짐은 검증할 가설')
    flow = [('MOVE', '이사·입주', '입구', '연 약 351만 가구', '연간 이사 가구(당사 추정)', '새 집 평면, 보유 가구·가전\n업체 기록을 처음 받음'),
            ('IMPROVE', '공간 활용·개선', '거주 중', '42.4%', '지금 집의 불편 ‘수납 부족’', '자녀 방 재구성\n수납 확장, 부분 시공'),
            ('CARE', '유지·관리', '거주 중', '30.6%', '지은 지 30년 넘은 주택(618만 호)', '설비 교체, 수리, 정기 청소·점검'),
            ('NEXT', '다음 이사', '다시 입구로', '3.7년', '임차 가구 평균 거주기간', '쌓인 집 기록을 다음 집으로')]
    gap = 0.2; w = (8.87 - gap * 3) / 4
    for i, (en, ko, tag, big, bd, use) in enumerate(flow):
        x = 0.56 + i * (w + gap)
        hi = i == 0
        box(s, x, 1.62, w, 0.56, ACC if hi else DARK)
        text(s, x + 0.14, 1.66, w - 0.2, 0.18, en, 7.5, True, LAV if hi else GREY1)
        text(s, x + 0.14, 1.84, w - 0.2, 0.3, ko, 12, True, WHITE)
        text(s, x + w - 1.0, 1.66, 0.88, 0.18, tag, 7.5, True, LAV if hi else GREY1, PP_ALIGN.RIGHT)
        box(s, x, 2.24, w, 1.66, LIGHT)
        text(s, x + 0.14, 2.32, w - 0.2, 0.4, big, 17 if len(big) > 6 else 20, True, ACC if hi else INK)
        text(s, x + 0.14, 2.74, w - 0.2, 0.3, bd, 7.5, False, SUB)
        line(s, x + 0.14, 3.1, x + w - 0.14, 3.1)
        text(s, x + 0.14, 3.17, w - 0.2, 0.18, '여기서 생기는 일', 7, True, MUTE)
        text(s, x + 0.14, 3.36, w - 0.2, 0.5, use, 8.5, True, INK, spacing=1.05)
        if i < 3:
            text(s, x + w, 2.8, gap, 0.3, '→', 12, True, ACC, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    text(s, 0.56, 3.96, 8.87, 0.2, '다음 이사는 다시 이사·입주(입구)로 이어짐', 8, True, ACC, PP_ALIGN.RIGHT)
    box(s, 0.56, 4.24, 8.87, 0.52, LAV)
    text(s, 0.72, 4.24, 1.3, 0.52, '해외 선례', 9, True, ACC, anchor=MSO_ANCHOR.MIDDLE)
    text(s, 1.9, 4.24, 7.4, 0.52, '중국 贝壳(KE Holdings)는 주택 중개에서 출발해 인테리어·가구와 임대관리로 넓혀, 2025년 매출의 약 39%를 두 사업에서 냄. 중개 매출이 줄어도 총매출은 +1.2%',
         8.5, True, INK, anchor=MSO_ANCHOR.MIDDLE)

    # ── 1-8 정리: 큰 시장 → 빈 공간 → 이사로 진입 ──
    s = content('MARKET ENTRY', '큰 시장의 빈 공간으로, 그 입구인 이사·입주부터',
                '주거 생애 전체를 목표로 두고, 고민과 지출이 가장 먼저 몰리는 이사·입주에서 시작',
                '출처: 앞 장 근거 종합. 연간 이사 가구 약 351만은 당사 추정(일반가구 2,249.5만, 2025 인구주택총조사 × 2년 이내 이사 31.2%, 2025년도 주거실태조사 ÷ 2). '
                '첫해 지출 약 2배는 미국 자료(NAHB 2026.8)')
    fun = [('큰 시장', '주거 생애 전체', '구하기 · 옮기기 · 채우기 · 고치고 맡기기 · 다시 옮기기', 5.3, LIGHT, INK),
           ('빈 공간', '업종 사이 판단·조합·실행', '단계마다 강자는 있지만 끝까지 잇는 곳은 없음', 4.4, DARK, WHITE),
           ('진입', '이사·입주', '연 약 351만 가구(당사 추정)', 3.5, ACC, WHITE)]
    cx = 0.56 + 5.3 / 2
    for i, (k, t1, t2, w, fill, fc) in enumerate(fun):
        y = 1.65 + i * 0.98
        x = cx - w / 2
        box(s, x, y, w, 0.86, fill)
        text(s, x, y + 0.08, w, 0.18, k, 8, True, MUTE if fill == LIGHT else LAV, PP_ALIGN.CENTER)
        text(s, x, y + 0.27, w, 0.3, t1, 13, True, fc, PP_ALIGN.CENTER)
        text(s, x, y + 0.58, w, 0.2, t2, 8, False, SUB if fill == LIGHT else LAV, PP_ALIGN.CENTER)
        if i < 2: text(s, cx - 0.2, y + 0.84, 0.4, 0.16, '▼', 7, True, MUTE, PP_ALIGN.CENTER)
    rx, rw = 6.1, 3.33
    text(s, rx, 1.62, rw, 0.2, '이사·입주부터인 이유', 10, True, SUB)
    rs = [('01', '몰린다', '고민·결정·지출·법정 기한이\n입주일 전후 몇 달에 겹침'),
          ('02', '비어 있다', '여러 업종 일정을 맞추고 다시 조정하는 곳은\n공개 자료상 없음'),
          ('03', '이어진다', '이사 때 받은 집 정보가\n개선·관리·다음 이사의 출발점')]
    for i, (n, k, d) in enumerate(rs):
        y = 1.92 + i * 0.86
        box(s, rx, y, rw, 0.78, LIGHT)
        circle_no(s, rx + 0.12, y + 0.12, n, 0.28, 8)
        text(s, rx + 0.5, y + 0.1, rw - 0.6, 0.3, k, 12, True, INK, anchor=MSO_ANCHOR.MIDDLE)
        text(s, rx + 0.5, y + 0.42, rw - 0.6, 0.34, d, 8, False, SUB, spacing=1.0)
    text(s, 0.56, 4.6, 8.87, 0.3, '나의 집을 이해하는 홈매니저 · 시작은 이사·입주, 사업의 범위는 생활 속 공간 문제', 10, True, ACC, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)


PARTS = [part1]          # 2부·3부는 여기에 함수로 더한다
for p in PARTS: p()
prs.part.rename_slide_parts([sid.rId for sid in prs.slides._sldIdLst])  # 지운 v2 장과 파일 이름이 겹치지 않게
prs.save(OUT)
subprocess.run([sys.executable, os.path.join(HERE, 'deck_korean_wrap.py'), OUT], check=True)
print('saved', OUT, len(prs.slides))
