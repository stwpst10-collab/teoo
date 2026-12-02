"""ROOMOVE IR 덱 v3 빌더 (2026-12-02 시작, 2026-12-03 확정 논리로 전체 재작성).
흐름(사용자 확정 2026-12-03): 크게 본다 → 이사로 시작하는 이유 → 이사 PROBLEM·SOLUTION → 다시 넓힌다
→ "이사에서 시작해, 그 집의 다음 일까지 맡는다"(한 단계씩 숫자로 증명하며 넓힘). 팀 역량 장은 넣지 않고 솔루션을 강조한다.
확장 수정(사용자 확정 2026-12-03 오후, 근거: 리서치/확장 논리 점검·근거 2026-12-03):
- (장 번호는 구분 장 넣기 전 기준. 실제 번호는 PG 표: 8→11, 13→17, 14→18, 19→24)
- SOLUTION(8~11장)은 '일정 맞추기'만. 가구·가전 배송·설치, 인터넷 설치 날짜는 일정표 칸으로만 보이고 판매·가입·커머스 말은 넣지 않음(정정 2026-12-03)
- 13장: 페르소나(지현네)의 주거 라이프사이클 시간 축 위 로드맵. 지금 이사 일정 → ① 입주 직후 커머스·인터넷/렌탈 가입
  → ② 입주 1년·거주 중 관리 → ③ 다음 이사, 단계마다 '이 숫자가 증명되면 다음을 연다'. 보험·매물은 3년 뒤 선택지
- 14장: 선례(반대 근거 먼저: Updater·MoveEasy, 확장한 곳은 다른 입구: Porch·Frontdoor·KE·아정당)
- 쓰지 않는 표현: "주거 전 과정을 가져간다", "주거 슈퍼앱", "데이터가 해자"
- v2 덱을 서식 원본으로만 쓴다(표지·CONTENT 레이아웃·자리표시자 서식). v2 장은 모두 지운다.
- 숫자는 리서치 파일의 검증 값만 쓴다(장 아래 출처 줄). BM(15~17장)은 '추후 확정' 뼈대만 둔다(사용자 2026-12-03).
- 확장 장(13~14장)은 PERSONA·SCENES·ROADMAP·OPTION·PRECEDENTS_SMALL·PRECEDENTS_BIG 목록만 고치면 다시 빌드되게 했다.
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
WARN = RGBColor(0xC1, 0x3A, 0x13); GREY1 = RGBColor(0xBD, 0xBD, 0xBD); GREY2 = RGBColor(0x9E, 0x9E, 0x9E)
F = 'Malgun Gothic'
L, R, W = 0.56, 9.43, 8.87          # 본문 왼쪽·오른쪽 끝, 폭

prs = Presentation(SRC)
_slides = list(prs.slides)
COVER, REF, DIV = _slides[1], _slides[6], _slides[2]       # 표지 · CONTENT 서식 · 구분 장(v2 3쪽 '01 · MARKET')
DIV_LAYOUT = DIV.slide_layout
DIV_SHAPES = [copy.deepcopy(sh._element) for sh in DIV.shapes]
DIV_BG = copy.deepcopy(DIV._element.cSld.bg) if DIV._element.cSld.bg is not None else None   # 검정 바탕은 장 자체 배경
LAYOUT = REF.slide_layout                                    # CONTENT
PH_FMT = {}
for ph in REF.placeholders:
    rp = ph.text_frame.paragraphs[0]
    PH_FMT[ph.placeholder_format.idx] = (copy.deepcopy(rp._p.pPr) if rp._p.pPr is not None else None,
                                         copy.deepcopy(rp.runs[0]._r.rPr) if rp.runs and rp.runs[0]._r.rPr is not None else None)
ids = prs.slides._sldIdLst
for sid in list(ids):
    if prs.slides.get(int(sid.get('id'))) is COVER: continue
    prs.part.drop_rel(sid.rId); ids.remove(sid)


# ── 헬퍼 ──
PG = {2: 3, 3: 4, 4: 5, 5: 7, 6: 8, 7: 9, 8: 11, 9: 12, 10: 13, 11: 14, 12: 15, 13: 17, 14: 18, 15: 20, 16: 21, 17: 22, 18: 23, 19: 24}


def pg(t):
    """구분 장 없이 매긴 장 번호(2~19)를 구분 장을 넣은 실제 번호로 바꾼다. 예: '7·10·11' → '9·13·14'."""
    return '·'.join(str(PG.get(int(x), x)) if x.isdigit() else x for x in t.split('·'))


def divider(no, title, sub):
    """v2 덱 구분 장(검정 바탕 · 'ROOMOVE' · 번호·영문 섹션 · 큰 제목 · 부제)을 그대로 복제해 글만 바꾼다."""
    sl = prs.slides.add_slide(DIV_LAYOUT)
    for ph in list(sl.placeholders): ph._element.getparent().remove(ph._element)
    if DIV_BG is not None: sl._element.cSld.insert(0, copy.deepcopy(DIV_BG))
    for el in DIV_SHAPES: sl.shapes._spTree.append(copy.deepcopy(el))
    texts = [sh for sh in sl.shapes if sh.has_text_frame]
    set_text(texts[1], no); set_text(texts[2], title); set_text(texts[3], sub)
    return sl


def set_text(shape, t, size=None):
    tf = shape.text_frame; p0 = tf.paragraphs[0]
    for p in tf.paragraphs[1:]: p._p.getparent().remove(p._p)
    for r in p0.runs[1:]: r._r.getparent().remove(r._r)
    p0.runs[0].text = t
    if size: p0.runs[0].font.size = Pt(size)


def text(sl, x, y, w, h, t, size=11, bold=False, color=INK, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, spacing=None):
    tb = sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)); tf = tb.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0; tf.word_wrap = True; tf.vertical_anchor = anchor
    for i, ln in enumerate(t.split('\n')):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph(); para.alignment = align
        if spacing: para.line_spacing = spacing
        r = para.add_run(); r.text = ln; r.font.size = Pt(size); r.font.bold = bold; r.font.color.rgb = color; r.font.name = F
        r._r.get_or_add_rPr().set('lang', 'ko-KR'); r._r.rPr.append(r._r.rPr.makeelement(qn('a:ea'), {'typeface': F}))
    return tb


def noshadow(shape):
    spPr = shape._element.spPr
    if spPr.find(qn('a:effectLst')) is None: spPr.append(spPr.makeelement(qn('a:effectLst'), {}))


def box(sl, x, y, w, h, fill, shape=MSO_SHAPE.RECTANGLE, line=None, dash=False, lw=0.75):
    s = sl.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is None: s.fill.background()
    else: s.fill.solid(); s.fill.fore_color.rgb = fill
    if line:
        s.line.color.rgb = line; s.line.width = Pt(lw)
        if dash: s.line.dash_style = 4
    else: s.line.fill.background()
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE: s.adjustments[0] = 0.08
    noshadow(s)
    return s


def line(sl, x1, y1, x2, y2, color=LINE, w=0.75):
    ln = sl.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2), Inches(y2)); ln.line.color.rgb = color; ln.line.width = Pt(w); noshadow(ln)
    return ln


def circle_no(sl, x, y, n, d=0.3, size=8.5, fill=ACC):
    box(sl, x, y, d, d, fill, MSO_SHAPE.OVAL)
    text(sl, x, y, d, d, n, size, True, WHITE, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)


def bar_msg(sl, y, t, fill=ACC, fc=WHITE, size=10.5, h=0.38):
    box(sl, L, y, W, h, fill)
    text(sl, L + 0.15, y, W - 0.3, h, t, size, True, fc, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)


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


# ── 데모 화면 목업(와이어프레임 `솔루션 강조 설계 2026-12-03/데모 화면 와이어프레임.html` 기준) ──
DAYS = [13, 14, 15, 16, 17, 18]


def phone(sl, x, y, w, h, lab, title, sub, hi=False):
    box(sl, x, y, w, h, WHITE, MSO_SHAPE.ROUNDED_RECTANGLE, ACC if hi else LINE, lw=2 if hi else 0.75)
    text(sl, x + 0.1, y + 0.1, w - 0.2, 0.15, lab, 6.5, True, ACC)
    text(sl, x + 0.1, y + 0.27, w - 0.2, 0.2, title, 9, True, INK)
    text(sl, x + 0.1, y + 0.48, w - 0.2, 0.16, sub, 6.5, False, SUB)
    return y + 0.7


def field(sl, x, y, w, k, v, vc=ACC, h=0.2, size=7):
    box(sl, x, y, w, h, LIGHT)
    text(sl, x + 0.06, y, w * 0.5, h, k, size, False, INK, anchor=MSO_ANCHOR.MIDDLE)
    text(sl, x + w * 0.4, y, w * 0.6 - 0.06, h, v, size, True, vc, PP_ALIGN.RIGHT, MSO_ANCHOR.MIDDLE)


def gantt(sl, x, y, w, rows, lab_w=0.62, rh=0.21, size=6.5, axis=8):
    """rows: (이름, 시작일, 길이(일), 색). 위에 날짜 축(13~18일)."""
    gw = w - lab_w; dw = gw / len(DAYS)
    for k, d in enumerate(DAYS):
        text(sl, x + lab_w + k * dw, y, dw, 0.14, str(d), axis * 0.8, False, MUTE, PP_ALIGN.CENTER)
    line(sl, x + lab_w, y + 0.16, x + w, y + 0.16)
    for i, (nm, d0, ln, c) in enumerate(rows):
        yy = y + 0.21 + i * rh
        text(sl, x, yy, lab_w - 0.04, rh - 0.03, nm, size, True, WARN if c == WARN else INK, anchor=MSO_ANCHOR.MIDDLE)
        box(sl, x + lab_w + (d0 - DAYS[0]) * dw + 0.01, yy + 0.02, max(ln * dw - 0.02, 0.06), rh - 0.07, c)
    return y + 0.21 + len(rows) * rh


def caption(sl, x, y, w, t):
    line(sl, x + 0.1, y, x + w - 0.1, y, LINE)
    text(sl, x + 0.1, y + 0.05, w - 0.2, 0.36, t, 6.5, True, INK, spacing=1.0)


def btn(sl, x, y, w, t, h=0.22):
    box(sl, x, y, w, h, ACC, MSO_SHAPE.ROUNDED_RECTANGLE)
    text(sl, x, y, w, h, t, 7.5, True, WHITE, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)


def card(sl, x, y, w, t, h=0.24, size=6.5):
    box(sl, x, y, w, h, LAV, MSO_SHAPE.ROUNDED_RECTANGLE)
    text(sl, x + 0.06, y, w - 0.12, h, t, size, True, ACC, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)


PLAN = [('입주청소', 13, 1, DARK), ('이사 오전', 14, 1, DARK), ('에어컨·인터넷', 14, 1, DARK), ('침대·소파', 15, 1, DARK)]
MOVED = [('잔금 →16', 16, 1, ACC), ('청소 불가', 16, 1, WARN), ('이사', 17, 1, ACC), ('에어컨·인터넷', 17, 1, ACC), ('배송', 18, 1, ACC)]


# ════════════════════════ 1. 표지 ════════════════════════
def s01_cover():
    for sh in COVER.shapes:
        if not sh.has_text_frame: continue
        t = sh.text_frame.text
        if t.startswith('CJ 사내벤처'): set_text(sh, 'CJ 사내벤처 IR Deck · V3')
        elif t == '나의 집을 이해하는 홈매니저':
            set_text(sh, '이삿날만 정하세요.\n업체 일정은 저희가 맞춥니다.', 24)
            sh.text_frame.paragraphs[0].runs[0].text = '이삿날만 정하세요.'
            p2 = copy.deepcopy(sh.text_frame.paragraphs[0]._p); sh.text_frame._txBody.append(p2)
            sh.text_frame.paragraphs[1].runs[0].text = '업체 일정은 저희가 맞춥니다.'
        elif t in ('AI 주거라이프사이클 플랫폼', 'AI 기반 공간 솔루션 및 주거 커머스'):
            set_text(sh, '이사에서 시작해, 그 집의 다음 일까지 맡습니다', 13)
            sh.top = Inches(3.05)


# ════════════════════════ 2~4. 크게 본다 ════════════════════════
def s02_market():
    s = content('MARKET', '한국 가구는 집을 채우고 고치는 데 한 해 약 28조 원을 쓴다',
                '가구와 가전을 사고, 고치고, 집안일을 맡기는 데 쓴 돈만 더한 값이다',
                '출처: 국가데이터처 「2025년 4/4분기 가계동향조사(연간 지출 포함)」(2026-02-26) 가구당 월평균 × 일반가구 2,249.5만(2025 인구주택총조사 등록센서스), 당사 계산. '
                '항목별 반올림 오차 ±0.13조. 이사·중개보수·인테리어 공사는 공식 금액이 없어 빠짐. 월세·관리비(주거비)는 넣지 않음')
    text(s, L, 1.62, 3.0, 0.2, '2025년, 가구가 쓴 돈', 10, True, SUB)
    text(s, L, 1.86, 3.0, 0.75, '약 28조 원', 40, True, INK)
    text(s, L, 2.62, 3.0, 0.4, '월 10만 4천 원 × 12개월\n× 일반가구 2,249.5만', 9, False, SUB, spacing=1.05)
    items = [('가구·조명', 4.9, '가구와 조명 구입', LIGHT, INK), ('가전', 9.2, '냉장고·세탁기 등', LIGHT, INK),
             ('가전 수리·렌탈', 4.0, '2025년 +7.6%', LAV, ACC), ('가사서비스', 2.7, '가사도우미·청소', LIGHT, INK),
             ('집 수리', 7.3, '수선 자재·수리', LIGHT, INK)]
    x0, y0, tw, gh = 3.85, 1.66, R - 3.85, 0.4
    text(s, x0, 1.62 - 0.02, tw, 0.2, '무엇에 썼나 (조 원)', 9, True, MUTE)
    for i, (nm, v, d, fill, fc) in enumerate(items):
        y = 1.9 + i * 0.42
        text(s, x0, y, 1.25, gh - 0.06, nm, 9.5, True, INK, anchor=MSO_ANCHOR.MIDDLE)
        bw = (tw - 1.3 - 0.55) * v / 9.2
        box(s, x0 + 1.3, y + 0.03, bw, gh - 0.12, ACC if fill == LAV else DARK)
        text(s, x0 + 1.3 + bw + 0.06, y, 0.5, gh - 0.06, f'{v}', 11, True, ACC if fill == LAV else INK, anchor=MSO_ANCHOR.MIDDLE)
    box(s, L, 3.2, 3.0, 0.95, None, line=GREY1, dash=True)
    text(s, L + 0.12, 3.27, 2.8, 0.2, '여기에 아직 안 넣은 돈', 8.5, True, SUB)
    text(s, L + 0.12, 3.5, 2.8, 0.6, '이사 · 중개보수 · 인테리어 공사\n공식 금액이 없어 빠짐 → 실제 판은 더 큼', 8.5, False, SUB, spacing=1.05)
    bar_msg(s, 4.38, '이 돈은 이사할 때 한꺼번에 나가고, 사는 동안 다시 나간다')


def s03_shift():
    s = content('MARKET · WHY NOW', '집 일을 업체와 이어 주는 회사는 4년 새 몇 배로 컸다',
                '숨고 매출은 4.7배, 오늘의집은 2.7배가 됐고, 가구를 파는 쪽은 제자리다',
                '출처: 브레이브모바일(숨고)·버킷플레이스(오늘의집, 별도)·한샘(연결, 2025 잠정) 감사보고서·공시(DART), 국가데이터처 「온라인쇼핑동향」(가구, 2025 잠정). '
                '가사서비스 −25.7%는 가계동향조사 2025 연간. 변화율은 당사 계산. 회사 매출이지 시장 크기는 아님')
    text(s, L, 1.62, 5.6, 0.2, '2021 → 2025 매출·거래액', 10, True, SUB)
    bars = [('숨고', '집 일 견적 연결', 151.8, 719.8, '4.7배', ACC), ('오늘의집', '집꾸미기·시공 연결', 1176.3, 3215.7, '2.7배', ACC),
            ('온라인 가구 거래액', '물건 판매', None, None, '+2.5%', GREY2), ('한샘', '전통 가구 강자', None, None, '−21.8%', GREY2)]
    for i, (nm, tag, a, b, big, c) in enumerate(bars):
        y = 1.92 + i * 0.6
        box(s, L, y, 5.6, 0.52, LIGHT)
        text(s, L + 0.15, y + 0.06, 1.8, 0.22, nm, 10.5, True, INK)
        text(s, L + 0.15, y + 0.29, 1.8, 0.18, tag, 7.5, False, SUB)
        if a:
            text(s, L + 2.0, y, 2.2, 0.52, f'{a:,.1f}억 → {b:,.1f}억 원', 9, False, SUB, anchor=MSO_ANCHOR.MIDDLE)
        text(s, L + 4.0, y, 1.45, 0.52, big, 18, True, c, PP_ALIGN.RIGHT, MSO_ANCHOR.MIDDLE)
    rx, rw = 6.4, R - 6.4
    box(s, rx, 1.92, rw, 2.32, DARK)
    text(s, rx + 0.18, 2.04, rw - 0.3, 0.2, '정직하게 볼 것', 9, True, GREY1)
    text(s, rx + 0.18, 2.3, rw - 0.3, 0.5, '−25.7%', 26, True, WHITE)
    text(s, rx + 0.18, 2.86, rw - 0.3, 0.5, '2025년 가구의 가사서비스 지출\n(집 수리 −11.5%)', 8.5, False, GREY1, spacing=1.05)
    line(s, rx + 0.18, 3.42, rx + rw - 0.18, 3.42, SUB)
    text(s, rx + 0.18, 3.5, rw - 0.3, 0.7, '가계가 집안일을 맡기는 돈은 오히려 줄었다.\n커진 것은 이어 주는 회사다', 8.5, True, WHITE, spacing=1.05)
    bar_msg(s, 4.4, '고객은 물건 파는 곳보다, 집 일을 이어 주는 곳으로 옮겨 가고 있다')


def s04_gap():
    s = content('COMPETITION', '견적은 다들 모아 준다. 날짜가 바뀌면 다시 맞춰 주는 곳은 없다',
                '여러 업체 일정을 한 표로 묶고, 바뀌면 다시 맞추는 국내 대중 서비스는 공개 자료에서 찾지 못했다',
                '출처: 각 사 누리집·앱 소개·보도자료(2026-11~12 확인), 오늘의집 무빙패스 보도(2026-10), 아정당 Q&A, 무브제 누리집. 로그인 뒤 앱 화면은 보지 못함. '
                '○ 함 · △ 일부·조건부 · × 확인 범위에서 없음. 당사 정리')
    cols = ['여러 업종 견적 한 번에', '일정을 한 표로 묶기', '하나가 바뀌면 다시 맞추기']
    rows = [('오늘의집 무빙패스', '이사 고객 멤버십(2026.10)', ['○', '×', '×']),
            ('미소 · 다이사', '청소~인터넷 한 번에 요청', ['○', '△ 체크리스트', '×']),
            ('아정당', '인터넷·렌탈 가입, 이사 연결', ['△ 각각 상담', '×', '△ 같은 업종 안']),
            ('홈닉(삼성물산)', '제휴 신축 단지 입주', ['○ 이사 없음', '×', '×']),
            ('무브제', '전담 디렉터, 유료', ['○', '○ 사람이 대행', '△ 사람이 대응'])]
    x0, nw, cw = L, 2.55, (W - 2.55) / 3
    y = 1.66
    for j, c in enumerate(cols):
        text(s, x0 + nw + j * cw, y, cw, 0.22, c, 8.5, True, SUB, PP_ALIGN.CENTER)
    for i, (nm, d, v) in enumerate(rows):
        yy = 1.92 + i * 0.4
        box(s, x0, yy, W, 0.36, LIGHT)
        text(s, x0 + 0.12, yy + 0.03, nw - 0.2, 0.18, nm, 9, True, INK)
        text(s, x0 + 0.12, yy + 0.2, nw - 0.2, 0.14, d, 6.5, False, SUB)
        for j, t in enumerate(v):
            c = INK if t.startswith('○') else (SUB if t.startswith('△') else MUTE)
            text(s, x0 + nw + j * cw, yy, cw, 0.36, t, 9 if len(t) > 1 else 12, True, c, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    yy = 1.92 + 5 * 0.4 + 0.04
    box(s, x0, yy, W, 0.42, ACC)
    text(s, x0 + 0.12, yy, nw - 0.2, 0.42, 'ROOMOVE', 11, True, WHITE, anchor=MSO_ANCHOR.MIDDLE)
    for j, t in enumerate(['○', '○ 자동', '○ 자동 · 예외만 사람']):
        text(s, x0 + nw + j * cw, yy, cw, 0.42, t, 10, True, WHITE, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    text(s, L, 4.4, W, 0.4, '비어 있는 곳은 날짜가 바뀌는 순간이다. 그 순간이 가장 자주 오는 때가 이사다',
         10, True, INK, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)


# ════════════════════════ 5~6. 왜 이사부터 ════════════════════════
def s05_why_often():
    s = content('WHY MOVING · 01', '세입자는 2년마다 이사하고, 그때마다 먼저 검색한다',
                '전체 이동은 줄었지만, 20대와 세입자의 이사는 줄지 않았다',
                '출처: 국가데이터처 「2025년 국내인구이동통계」(2026-01-28, 헤럴드경제 인용), 국토교통부 「2025년도 주거실태조사」(2026-11-17, 비즈워치 인용), '
                '당근 보도자료(2024-10-24, 2024-09-21~10-20 전년 대비, 회사 발표). 20대 인구 자체가 줄어 절대 수는 줄 수 있음')
    # ① 반대 근거 먼저
    box(s, L, 1.64, 2.75, 2.6, LIGHT)
    text(s, L + 0.15, 1.74, 2.5, 0.2, '먼저 말할 반대 근거', 8.5, True, MUTE)
    text(s, L + 0.15, 1.98, 2.5, 0.45, '611.8만 명', 22, True, SUB)
    text(s, L + 0.15, 2.46, 2.5, 0.4, '2025년 국내 이동자\n1974년 이후 가장 적음', 8.5, False, SUB, spacing=1.05)
    line(s, L + 0.15, 2.98, L + 2.6, 2.98)
    text(s, L + 0.15, 3.06, 2.5, 0.2, '그런데 20대 이동률', 8.5, True, INK)
    text(s, L + 0.15, 3.28, 2.5, 0.45, '24.3% ↑', 22, True, ACC)
    text(s, L + 0.15, 3.76, 2.5, 0.4, '연령대 중 유일하게 오름\n줄어든 원인은 고령화·신축 입주 감소', 7.5, False, SUB, spacing=1.05)
    # ② 2년 안 이사
    x2, w2 = 3.46, 3.2
    text(s, x2, 1.64, w2, 0.2, '최근 2년 안에 이사 온 가구', 9.5, True, SUB)
    bars = [('월세', 58.2, ACC), ('전세', 49.9, ACC), ('전체', 31.2, GREY2), ('자가', 16.2, GREY2)]
    for i, (nm, v, c) in enumerate(bars):
        y = 1.96 + i * 0.52
        text(s, x2, y, 0.5, 0.36, nm, 10, True, INK, anchor=MSO_ANCHOR.MIDDLE)
        bw = 2.0 * v / 58.2
        box(s, x2 + 0.55, y + 0.04, bw, 0.28, c)
        text(s, x2 + 0.6 + bw, y, 0.7, 0.36, f'{v}%', 11, True, c if c == ACC else SUB, anchor=MSO_ANCHOR.MIDDLE)
    text(s, x2, 4.04, w2, 0.2, '비자발적 이사 1위는 계약 만기(20.6%)', 7.5, False, SUB)
    # ③ 스스로 찾아온다
    x3, w3 = 6.85, R - 6.85
    box(s, x3, 1.64, w3, 2.6, DARK)
    text(s, x3 + 0.16, 1.74, w3 - 0.3, 0.2, '이사철, 고객이 먼저 검색한다', 8.5, True, GREY1)
    text(s, x3 + 0.16, 2.0, w3 - 0.3, 0.45, '약 2배', 24, True, WHITE)
    text(s, x3 + 0.16, 2.48, w3 - 0.3, 0.2, '당근 ‘이사’ 검색량(가을 이사철 한 달)', 7.5, False, GREY1)
    text(s, x3 + 0.16, 2.86, w3 - 0.3, 0.45, '+73%', 24, True, WHITE)
    text(s, x3 + 0.16, 3.34, w3 - 0.3, 0.2, '이사 업체 이용 전환(전년 대비)', 7.5, False, GREY1)
    text(s, x3 + 0.16, 3.78, w3 - 0.3, 0.4, '피할 수 없는 일이라\n때가 되면 먼저 찾는다', 8, True, LAV, spacing=1.05)
    bar_msg(s, 4.4, '광고를 하지 않아도 고객이 정해진 때에 먼저 찾아온다. 고객을 싸게 만날 수 있다')


def s06_why_tangled():
    s = content('WHY MOVING · 02', '이사 한 번에 15곳 안팎에 연락하고, 예약하는 때도 다 다르다',
                '날짜 하나가 밀리면 뒤에 잡아 둔 예약이 줄줄이 흔들린다',
                '출처: 아정당 이사 체크리스트(업체 자료) 항목을 당사가 집계(42개 중 28개 외부 연락, 연락처 15곳 안팎), 예약 시점도 같은 업체 자료. 전월세 신고 30일은 정부 발표(뉴시스 2025-04-28). '
                '신축 미입주 사유는 주택산업연구원 입주전망(2026-06, 세계일보 인용)')
    text(s, L, 1.62, 5.7, 0.2, '이삿날 기준, 언제 무엇을 예약하나 (업체 자료)', 9.5, True, SUB)
    tl_x, tl_w = L + 0.55, 4.7
    pts = [('2~3개월 전', '이사업체', 0.0), ('3~4주 전', '입주청소 · 에어컨', 0.38), ('1~2주 전', '인터넷', 0.6),
           ('2~3일 전', '도시가스', 0.8), ('이삿날', '', 0.9), ('이사 뒤 30일', '전월세 신고', 1.0)]
    yl = 2.55
    line(s, tl_x, yl, tl_x + tl_w, yl, LINE, 1.5)
    for i, (when, what, t) in enumerate(pts):
        px = tl_x + t * tl_w
        mv = when == '이삿날'
        box(s, px - 0.07, yl - 0.07, 0.14, 0.14, ACC if mv else DARK, MSO_SHAPE.OVAL)
        up = i % 2 == 0
        text(s, px - 0.55, yl - 0.5 if up else yl + 0.14, 1.1, 0.18, when, 8, True, ACC if mv else INK, PP_ALIGN.CENTER)
        if what: text(s, px - 0.55, yl - 0.32 if up else yl + 0.32, 1.1, 0.18, what, 7.5, False, SUB, PP_ALIGN.CENTER)
    nums = [('42개 중 28개', '체크리스트 중 외부 업체·기관에\n연락해야 하는 일'), ('15곳 안팎', '서로 다른 연락처 수')]
    for i, (big, d) in enumerate(nums):
        x = L + i * 2.9
        box(s, x, 3.2, 2.8, 1.0, LIGHT)
        text(s, x + 0.14, 3.28, 2.6, 0.4, big, 18, True, INK)
        text(s, x + 0.14, 3.7, 2.6, 0.45, d, 8, False, SUB, spacing=1.05)
    rx, rw = 6.45, R - 6.45
    box(s, rx, 1.64, rw, 2.56, DARK)
    text(s, rx + 0.16, 1.74, rw - 0.3, 0.2, '날짜는 실제로 밀린다', 8.5, True, GREY1)
    text(s, rx + 0.16, 1.98, rw - 0.3, 0.45, '83.6%', 26, True, WHITE)
    text(s, rx + 0.16, 2.48, rw - 0.3, 0.35, '신축 아파트에 제때 못 들어간 이유 1~3위 합\n(전국 입주율 69.9%, 2026.6)', 7.5, False, GREY1, spacing=1.05)
    for i, (k, v) in enumerate([('기존 집 매각 지연', '36.7%'), ('잔금대출 미확보', '26.5%'), ('세입자 미확보', '20.4%')]):
        y = 3.0 + i * 0.36
        line(s, rx + 0.16, y, rx + rw - 0.16, y, SUB)
        text(s, rx + 0.16, y + 0.04, 1.8, 0.3, k, 8.5, False, WHITE, anchor=MSO_ANCHOR.MIDDLE)
        text(s, rx + rw - 1.0, y + 0.04, 0.84, 0.3, v, 10, True, WHITE, PP_ALIGN.RIGHT, MSO_ANCHOR.MIDDLE)
    bar_msg(s, 4.4, '2년마다 오고, 먼저 찾아오고, 일정이 꼬인다. 그래서 이사부터 시작한다')


# ════════════════════════ 7. PROBLEM ════════════════════════
def s07_problem():
    s = content('PROBLEM', '이사하는 가족은 업체 대여섯 곳의 날짜를 혼자 맞춘다',
                '처음 맞추기도 어렵고, 하나가 밀리면 전부 다시 맞추고, 당일엔 추가 비용까지 나온다',
                '출처: 엠브레인 트렌드모니터 이사 조사(2019-12, 이사 경험자 1,000명), 한국소비자원 자료 인용 보도(인테리어 SBS Biz 2026-10-07, 온라인 가구 경향신문 2026-06-16, 소규모 이사 헤럴드경제 2026-04-20), '
                '서울시 누리집(이사 피해구제 2023~2025). ‘대여섯 곳’은 예시 가족 기준(실측 전). 소비자원에 ‘업체 사이 일정 충돌’ 분류는 따로 없음')
    # 왼쪽: 가족 한 명에게 몰리는 선
    cx, cy = 2.05, 3.05
    vendors = ['이사', '입주청소', '가구 배송', '인터넷', '에어컨']
    import math
    for i, v in enumerate(vendors):
        a = math.radians(-90 + i * 72)
        vx, vy = cx + 1.0 * math.cos(a), cy + 1.0 * math.sin(a)
        line(s, cx, cy, vx, vy, GREY1, 1)
        box(s, vx - 0.45, vy - 0.15, 0.9, 0.3, LIGHT, MSO_SHAPE.ROUNDED_RECTANGLE)
        text(s, vx - 0.45, vy - 0.15, 0.9, 0.3, v, 8, True, INK, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    box(s, cx - 0.42, cy - 0.27, 0.84, 0.54, DARK, MSO_SHAPE.OVAL)
    text(s, cx - 0.42, cy - 0.27, 0.84, 0.54, '가족', 11, True, WHITE, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    text(s, L, 4.25, 2.8, 0.2, '전화·견적·날짜 메모를 가족이 혼자', 8, True, SUB, PP_ALIGN.CENTER)
    probs = [('01', '“업체마다 따로 전화해서 날짜를 내가 맞춰요”', '80.9%', '이사 준비가 복잡하고 어렵다(2019)'),
             ('02', '“하나가 밀리면 나머지를 다 다시 바꿔야 해요”', '25.2% · 26.4%', '인테리어 피해 중 공사 기간 미준수 등 · 가구 배송 피해 중 지연·미배송'),
             ('03', '“당일에 가서야 추가 비용이 있다고 해요”', '603 → 961건', '이사 피해구제 3년 연속 증가 · 소규모 이사 추가 비용 24.9%')]
    rx, rw = 3.65, R - 3.65
    for i, (n, q, big, d) in enumerate(probs):
        y = 1.64 + i * 0.88
        box(s, rx, y, rw, 0.8, LIGHT)
        circle_no(s, rx + 0.12, y + 0.12, n, 0.28, 8)
        text(s, rx + 0.5, y + 0.1, 3.3, 0.3, q, 9.5, True, INK, anchor=MSO_ANCHOR.MIDDLE)
        text(s, rx + 0.5, y + 0.44, 3.3, 0.32, d, 7, False, SUB, spacing=1.0)
        text(s, rx + 3.85, y, rw - 3.97, 0.8, big, 15, True, WARN if i else INK, PP_ALIGN.RIGHT, MSO_ANCHOR.MIDDLE)
    bar_msg(s, 4.4, '업체 하나하나는 제 일을 한다. 업체와 업체 사이 날짜를 맞춰 줄 사람이 없다', LAV, ACC, 10)


# ════════════════════════ 8~12. SOLUTION ════════════════════════
def s08_solution():
    s = content('SOLUTION', '이삿날과 잔금일만 넣으면 업체 일정이 순서대로 잡힌다',
                '하나가 밀리면 뒤의 일도 같이 옮겨지고, 업체는 우리 집 층수와 가구 크기를 알고 온다',
                '화면은 설명용 목업, 날짜·층수는 예시 가족(수도권 아파트 → 아파트, 30대 부부·아이 1명) 기준. 1단계(MVP)에서는 업체 확정을 매니저가 전화로 받고, 고객 화면은 같다')
    # 입력 화면
    x, y, w, h = L, 1.6, 2.35, 2.75
    yy = phone(s, x, y, w, h, '① 입력', '날짜 두 개만 넣어요', '주소를 넣으면 층수·엘리베이터를 물어요')
    for i, (k, v, c) in enumerate([('이삿날', '3월 14일', ACC), ('잔금일', '3월 13일', ACC), ('지금 집', '○○동 12층', INK), ('새집', '△△동 18층', INK)]):
        field(s, x + 0.12, yy + i * 0.25, w - 0.24, k, v, c, 0.21, 7.5)
    text(s, x + 0.12, yy + 1.04, w - 0.24, 0.3, '☑ 이사  ☑ 입주청소  ☑ 가구·가전 배송\n☑ 인터넷 설치  ☑ 에어컨 이전 설치', 6.5, False, INK, spacing=1.0)
    btn(s, x + 0.12, y + h - 0.34, w - 0.24, '일정 짜기')
    # 화살표
    box(s, 3.05, 2.75, 0.5, 0.4, ACC, MSO_SHAPE.RIGHT_ARROW)
    # 일정표
    x2, w2 = 3.7, R - 3.7
    box(s, x2, 1.6, w2, 2.75, WHITE, MSO_SHAPE.ROUNDED_RECTANGLE, LINE)
    text(s, x2 + 0.16, 1.7, 3, 0.15, '② 일정표', 6.5, True, ACC)
    text(s, x2 + 0.16, 1.87, 4.5, 0.22, '순서대로 놓였어요 · 업체 5곳에 요청서를 보냈어요', 9.5, True, INK)
    rows = [('잔금', 13, 1, GREY2)] + PLAN[:2] + [('에어컨·인터넷 설치', 14, 1, DARK), ('가구·가전 배송·설치', 15, 1, DARK)]
    gantt(s, x2 + 0.16, 2.2, w2 - 0.32, rows, lab_w=1.3, rh=0.3, size=8.5, axis=9)
    card(s, x2 + 0.16, 3.98, w2 - 0.32, '순서 규칙: 청소는 짐 들어오기 전 · 에어컨·인터넷 설치는 이사 당일 오후 · 가구·가전 배송·설치는 이사 다음 날', 0.26, 7.5)
    keys = [('날짜 두 개', '이삿날·잔금일만'), ('같이 옮겨진다', '뒤의 일이 따라 움직임'), ('미리 알고 온다', '집 조건이 요청서로')]
    for i, (k, d) in enumerate(keys):
        x = L + i * (W / 3)
        circle_no(s, x, 4.47, f'0{i + 1}', 0.28, 8)
        text(s, x + 0.36, 4.43, 1.3, 0.36, k, 10, True, INK, anchor=MSO_ANCHOR.MIDDLE)
        text(s, x + 1.45, 4.43, W / 3 - 1.5, 0.36, d, 7.5, False, SUB, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)


def s09_before_after():
    s = content('SOLUTION · BEFORE / AFTER', '같은 이사인데, 가족은 날짜 하나만 고치면 된다',
                '지금은 업체 다섯 곳에 다시 전화하고, ROOMOVE에서는 확인을 한 번 누른다',
                '예시 가족 시나리오(수도권 아파트 → 아파트, 맡길 일 5개: 이사·입주청소·침대·소파 배송·인터넷 설치·에어컨 이전). 가족이 실제로 한 연락 수는 MVP에서 처음 잰다')
    scenes = [('6주 전', '이사·청소·인터넷·에어컨 업체에\n각각 전화, 날짜는 메모장에', '날짜 두 개·주소 입력\n→ 일정표와 요청서가 한 번에'),
              ('2주 전', '잔금일 3일 밀림 → 다섯 곳에 다시 전화\n청소는 못 잡아 이사 뒤로 밀림', '날짜 하나 고침 → 뒤의 일이 같이 옮겨짐\n청소는 대안 업체 → ‘확인’'),
              ('이사 당일', '“엘리베이터에 소파가 안 들어가요,\n사다리차 추가요”', '엘리베이터·소파 크기가 요청서에 있어\n사다리차가 견적에 이미 포함'),
              ('다음 주', '가구 배송이 밀려 바닥에서 잠\n업체마다 따로 항의', 'ROOMOVE 창구 한 곳이 업체와 조율\n결과는 우리 집 기록으로')]
    lw, cw = 1.0, (W - 1.0 - 0.1) / 2
    xb, xa = L + lw + 0.05, L + lw + 0.1 + cw
    text(s, xb, 1.6, cw, 0.24, 'BEFORE · 지금', 9.5, True, SUB, PP_ALIGN.CENTER)
    text(s, xa, 1.6, cw, 0.24, 'AFTER · ROOMOVE', 9.5, True, ACC, PP_ALIGN.CENTER)
    for i, (when, b, a) in enumerate(scenes):
        y = 1.88 + i * 0.62
        box(s, L, y, lw, 0.56, DARK)
        text(s, L, y, lw, 0.56, when, 10, True, WHITE, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
        box(s, xb, y, cw, 0.56, LIGHT)
        text(s, xb + 0.14, y, cw - 0.25, 0.56, b, 8.5, False, SUB, anchor=MSO_ANCHOR.MIDDLE, spacing=1.05)
        box(s, xa, y, cw, 0.56, LAV)
        text(s, xa + 0.14, y, cw - 0.25, 0.56, a, 8.5, True, ACC, anchor=MSO_ANCHOR.MIDDLE, spacing=1.05)
    bar_msg(s, 4.42, '지금: 업체 다섯 곳에 다시 전화   →   ROOMOVE: 날짜 하나 고치고 확인', DARK)


def s10_aha():
    s = content('SOLUTION · DEMO', '잔금일이 사흘 밀려도, 전화 다섯 통 대신 확인 한 번이면 된다',
                '뒤의 일은 같이 옮겨지고, 날짜가 바뀐 업체에만 요청이 간다',
                '데모 45초, 날짜·업체·크기는 예시. 1단계(MVP)에서는 업체 확정을 매니저가 전화로 받는다(고객 화면은 같음). 일정 지연 근거: 인테리어 피해 중 공사 기간 미준수 등 25.2%(SBS Biz 2026-10-07), '
                '온라인 가구 피해 중 배송 지연·미배송 26.4%(경향신문 2026-06-16), 모두 소비자원 자료 인용 보도')
    n, g = 5, 0.08
    w = (W - g * (n - 1)) / n; y, h = 1.58, 3.2
    xs = [L + i * (w + g) for i in range(n)]
    # ① 입력
    x = xs[0]; yy = phone(s, x, y, w, h, '① 입력 · 0~8초', '날짜 두 개만', '주소로 층수를 물어요')
    for i, (k, v) in enumerate([('이삿날', '3/14'), ('잔금일', '3/13'), ('지금 집', '12층'), ('새집', '18층')]):
        field(s, x + 0.08, yy + i * 0.24, w - 0.16, k, v, ACC if i < 2 else INK, 0.2, 7)
    text(s, x + 0.08, yy + 1.0, w - 0.16, 0.4, '☑ 이사 ☑ 입주청소\n☑ 침대·소파 ☑ 인터넷\n☑ 에어컨', 6.5, False, INK, spacing=1.0)
    btn(s, x + 0.08, y + h - 0.78, w - 0.16, '일정 짜기')
    caption(s, x, y + h - 0.47, w, '“넣는 건 날짜 두 개와\n주소뿐입니다”')
    # ② 일정표
    x = xs[1]; yy = phone(s, x, y, w, h, '② 일정표 · 8~18초', '순서대로 놓였어요', '업체 5곳에 요청서 보냄')
    yy = gantt(s, x + 0.08, yy, w - 0.16, [('잔금', 13, 1, GREY2)] + PLAN, lab_w=0.66, rh=0.27, size=6.5)
    card(s, x + 0.08, yy + 0.08, w - 0.16, '요청서 5곳 보냄 · 확정 0/5')
    caption(s, x, y + h - 0.47, w, '“순서 규칙대로 놓이고,\n요청서가 한 번에”')
    # ③ 아하
    x = xs[2]; yy = phone(s, x, y, w, h, '③ 잔금일 변경 · 아하', '잔금일이 3일 밀렸어요', '뒤의 일이 같이 옮겨졌어요', hi=True)
    yy = gantt(s, x + 0.08, yy, w - 0.16, MOVED, lab_w=0.66, rh=0.27, size=6.5)
    card(s, x + 0.08, yy + 0.08, w - 0.16, '청소: 대안 업체 B · 3/16 오전 가능', 0.3)
    caption(s, x, y + h - 0.47, w, '“날짜 하나 고쳤는데,\n뒤의 일이 같이 옮겨졌습니다”')
    # ④ 확인
    x = xs[3]; yy = phone(s, x, y, w, h, '④ 확인 · 30~38초', '확인 한 번이면 돼요', '바뀐 업체에만 요청')
    for i, (k, v) in enumerate([('이사', '14 → 17'), ('에어컨·인터넷', '14 → 17'), ('침대·소파', '15 → 18'), ('입주청소', '업체 B · 16')]):
        field(s, x + 0.08, yy + i * 0.24, w - 0.16, k, v, ACC, 0.2, 6.5)
    card(s, x + 0.08, yy + 1.02, w - 0.16, '변경 요청 4곳 · 대안 1곳\n추가 비용 없음(예시)', 0.36)
    btn(s, x + 0.08, y + h - 0.78, w - 0.16, '확인')
    caption(s, x, y + h - 0.47, w, '“가족이 하는 건\n확인 한 번입니다”')
    # ⑤ 업체 알림
    x = xs[4]; yy = phone(s, x, y, w, h, '⑤ 업체 알림 · 38~45초', '업체는 집 조건도 받아요', '이사 업체가 받는 메시지')
    box(s, x + 0.08, yy, w - 0.16, 1.12, LIGHT, MSO_SHAPE.ROUNDED_RECTANGLE)
    text(s, x + 0.14, yy + 0.06, w - 0.28, 1.04, '[ROOMOVE] 일정 변경 요청\n이사 3/14 → 3/17 오전\n새집 18층 · 엘리베이터 있음\n소파 2,400mm → 사다리차 필요\n사다리차 견적에 포함',
         6.5, False, INK, spacing=1.05)
    btn(s, x + 0.08, yy + 1.2, w - 0.16, '수락')
    card(s, x + 0.08, yy + 1.5, w - 0.16, '고객 화면: 확정 5/5')
    caption(s, x, y + h - 0.47, w, '“바뀐 날짜와 집 조건을\n같이 받습니다”')


def s11_house():
    s = content('SOLUTION · 집 조건', '업체가 우리 집 층수와 소파 크기를 미리 알고 온다',
                '요청서에 먼저 적혀 있어서, 당일에 듣던 추가 비용이 견적에 미리 들어간다',
                '출처: 서울시 누리집(이사 피해구제 2023~2025), 한국소비자원 자료 인용 보도(소규모 이사 2025년 241건 중 추가 비용 24.9%, 헤럴드경제 2026-04-20·YTN 2026-04-24, 청소 20.5%). '
                '요청서는 설명용 목업(예시). 당일 추가 비용 평균 금액은 확인 필요')
    x, y, w, h = L, 1.6, 4.1, 2.68
    box(s, x, y, w, h, WHITE, MSO_SHAPE.ROUNDED_RECTANGLE, LINE)
    text(s, x + 0.18, y + 0.12, 3, 0.15, '업체가 받는 요청서', 7, True, ACC)
    text(s, x + 0.18, y + 0.3, 3.8, 0.24, '이사 · 3월 14일(토) 오전', 11, True, INK)
    rows = [('지금 집', '○○동 12층 · 엘리베이터 있음'), ('새집', '△△동 18층 · 엘리베이터 문 폭 기재'), ('큰 가구', '소파 길이 2,400mm · 침대 퀸'),
            ('같은 날 일정', '오후 에어컨 배관 · 인터넷 설치')]
    for i, (k, v) in enumerate(rows):
        field(s, x + 0.18, y + 0.66 + i * 0.3, w - 0.36, k, v, INK, 0.25, 8)
    box(s, x + 0.18, y + 1.92, w - 0.36, 0.3, RGBColor(0xFB, 0xE9, 0xE3), MSO_SHAPE.ROUNDED_RECTANGLE)
    text(s, x + 0.3, y + 1.92, w - 0.6, 0.3, '자동 표시: 소파가 엘리베이터에 안 들어감 → 사다리차 필요', 8, True, WARN, anchor=MSO_ANCHOR.MIDDLE)
    btn(s, x + 0.18, y + 2.3, w - 0.36, '사다리차 포함해 견적 보내기', 0.26)
    # 오른쪽 근거
    rx, rw = 4.9, R - 4.9
    nums = [('603 → 785 → 961건', '이사 피해구제, 3년 연속 증가(2023→2025)'), ('24.9%', '소규모 이사 피해 중 ‘추가 비용 요구’(2025)'), ('20.5%', '청소 피해 중 추가 비용 요구 비중')]
    for i, (big, d) in enumerate(nums):
        yy = 1.6 + i * 0.66
        box(s, rx, yy, rw, 0.58, LIGHT)
        text(s, rx + 0.15, yy + 0.04, rw - 0.3, 0.3, big, 15, True, INK)
        text(s, rx + 0.15, yy + 0.34, rw - 0.3, 0.2, d, 7.5, False, SUB)
    box(s, rx, 3.6, rw, 0.68, DARK)
    text(s, rx + 0.15, 3.66, rw - 0.3, 0.2, '문제가 생기면', 8, True, GREY1)
    text(s, rx + 0.15, 3.86, rw - 0.3, 0.38, '업체마다 따지지 않고, ROOMOVE 창구 한 곳에 말한다', 9.5, True, WHITE, spacing=1.0)
    bar_msg(s, 4.42, '당일에 듣던 “사다리차 추가요”를 견적에서 미리 본다', LAV, ACC, 10)


def s12_why_us():
    s = content('WHY US', '우리는 날짜가 바뀔 때 다시 맞춰 주는 일로 돈을 번다',
                '다른 곳은 연결할 때 돈을 받아 변경은 고객 몫이고, 우리는 업체 일이 끝나야 수수료를 받는다',
                '출처: 경쟁사 조사(2026-11-25) 7절, 오늘의집 무빙패스 보도(2026-10), 아정당 감사보고서(DART, 판매촉진비 매출의 55%), 각 사 누리집. ‘변경을 맡지 않는다’는 공개 자료에서 찾지 못했다는 뜻. '
                'MVP: 수도권 한 권역 10~15가구, 목표는 첫 측정 뒤 정함')
    hdr = ['', '돈을 받는 때', '그래서 바뀐 일정은']
    rows = [('오늘의집 무빙패스', '상품 판매 · 견적 신청(쿠폰)', '자기 상품·자기 시공 일정만'),
            ('숨고 · 짐싸', '견적 연결', '연결 뒤에는 고객과 업체가 직접'),
            ('아정당', '인터넷·렌탈 가입', '가입이 끝나면 일도 끝')]
    c0, c1, c2 = 1.9, 2.25, 2.4
    x0 = L
    for j, t in enumerate(hdr):
        xx = x0 + [0, c0, c0 + c1][j]
        text(s, xx + 0.1, 1.6, [c0, c1, c2][j], 0.2, t, 8, True, MUTE)
    for i, (a, b, c) in enumerate(rows):
        y = 1.84 + i * 0.4
        box(s, x0, y, c0 + c1 + c2, 0.36, LIGHT)
        text(s, x0 + 0.1, y, c0 - 0.1, 0.36, a, 9, True, INK, anchor=MSO_ANCHOR.MIDDLE)
        text(s, x0 + c0 + 0.1, y, c1 - 0.1, 0.36, b, 8.5, False, SUB, anchor=MSO_ANCHOR.MIDDLE)
        text(s, x0 + c0 + c1 + 0.1, y, c2 - 0.1, 0.36, c, 8.5, False, SUB, anchor=MSO_ANCHOR.MIDDLE)
    y = 1.84 + 3 * 0.4 + 0.02
    box(s, x0, y, c0 + c1 + c2, 0.42, ACC)
    text(s, x0 + 0.1, y, c0 - 0.1, 0.42, 'ROOMOVE', 10.5, True, WHITE, anchor=MSO_ANCHOR.MIDDLE)
    text(s, x0 + c0 + 0.1, y, c1 - 0.1, 0.42, '업체 일이 끝난 뒤 수수료', 9, True, WHITE, anchor=MSO_ANCHOR.MIDDLE)
    text(s, x0 + c0 + c1 + 0.1, y, c2 - 0.1, 0.42, '바뀌어도 끝까지 맞춰야 매출이 난다', 9, True, WHITE, anchor=MSO_ANCHOR.MIDDLE)
    rx = L + c0 + c1 + c2 + 0.15; rw = R - rx
    box(s, rx, 1.6, rw, 1.88, DARK)
    text(s, rx + 0.14, 1.7, rw - 0.25, 0.2, '우리만 가진 것', 8.5, True, GREY1)
    text(s, rx + 0.14, 1.93, rw - 0.25, 0.3, '이사 시점은 오늘의집·\n아정당도 안다', 7.5, False, GREY1, spacing=1.0)
    text(s, rx + 0.14, 2.32, rw - 0.25, 1.1, '업체마다 다른 날짜,\n그 집의 층수와 가구 크기,\n날짜가 바뀐 기록은\n우리만 갖고 있다\n\nMVP에서 처음 쌓는다',
         8.5, True, WHITE, spacing=1.0)
    text(s, L, 3.78, W, 0.2, 'MVP에서 증명할 숫자 3개', 9.5, True, SUB)
    proofs = [('가족이 직접 한 업체 연락 수', '고객이 편해지나', '목표: 첫 측정 뒤 정함'),
              ('일정 변경 1건 처리 시간', '우리가 감당하나', '첫 5건 → 다음 10건에서 줄어듦'),
              ('이사 1건 공헌이익', '돈이 남나', '0보다 크게')]
    pw = (W - 0.16) / 3
    for i, (k, q, t) in enumerate(proofs):
        x = L + i * (pw + 0.08)
        box(s, x, 4.02, pw, 0.78, LIGHT)
        text(s, x + 0.12, 4.07, pw - 0.2, 0.2, q, 7.5, True, ACC)
        text(s, x + 0.12, 4.26, pw - 0.2, 0.25, k, 10, True, INK)
        text(s, x + 0.12, 4.53, pw - 0.2, 0.2, t, 7.5, False, SUB)


# ════════════════════════ 13~14. 다시 넓힌다 (확장 논리 점검 결과로 바뀔 수 있음: 아래 목록만 고치면 됨) ════════════════════════
PRECEDENTS_SMALL = [  # 반대 근거: 이사가 본업인 회사 (회사, 숫자, 한 줄, 출처)
    ('Updater (미국)', '1건 약 1달러', '2017년 이사 236만 건 처리, 연매출 약 237만 달러', 'ASX 공시 · 당사 계산'),
    ('MoveEasy (미국)', '7,850만 달러', '인수 금액. 인수자가 매출 기여를 ‘중요하지 않은 수준’이라 밝힘', 'AppFolio 10-K FY2024'),
]
PRECEDENTS_BIG = [  # 확장한 곳: 다른 입구를 쥠 (회사, 입구 → 돈, 숫자, 출처)
    ('Porch (미국)', '입구: 주택 검사관 소프트웨어 → 보험', '보험 매출 2억 6,670만 달러\n= 연결 매출의 55%', 'SEC 10-K FY2025'),
    ('Frontdoor (미국)', '입구: 부동산 거래 → 주택 보증 연 갱신', '직접 가입 고객 갱신율 73%\n정의: 직접 가입 고객의 첫해 뒤 갱신 비율', 'SEC 10-K FY2023'),
    ('KE Holdings (중국)', '입구: 중개망 → 인테리어', '인테리어·가구 매출 154억 위안\n(2025, 전체의 약 16%)', '실적 공시'),
    ('아정당 (한국)', '입구: 인터넷·렌탈 가입 → 이사 연결', '매출 2,195.7억 · 영업이익 166.1억\n판매촉진비가 매출의 54.7%', 'DART 2025'),
]


PERSONA = ('지현네', '38세 맞벌이 · 초등 1학년 아이 · 수도권 아파트 전세 (11~13장 예시 가족)')
SCENES = [  # (때, 지현네 장면)
    ('전세 계약', '이삿날·잔금일이 정해짐'),
    ('이사·입주', '업체 대여섯 곳 날짜 맞추기'),
    ('입주 첫 달', '아이 방 책상·수납장, 인터넷 가입'),
    ('살면서 1~2년', '하자 점검, 에어컨 냄새, 작은 고장'),
    ('만기 3~6개월 전', '연장할지, 다음 집으로 갈지'),
]
ROADMAP = [  # (단계, 이름, 하는 일, 이 숫자가 증명되면 다음을 연다, 장면 시작·끝 칸, 표시)
    ('지금', '이사 일정 자동 조율', '수도권 한 권역 10~15가구에서 업체 날짜를 맞추고, 바뀌면 다시 맞춘다',
     '가족 연락 수가 줄고, 변경 처리가 빨라지고, 1건에 돈이 남는다', (0, 1), 'now'),
    ('다음 ①', '입주 직후 구매와 가입', '새집 크기와 배송일에 맞춰 가구·가전을 사게 하고, 인터넷·렌탈 가입을 이어 준다',
     '이사 고객 중 몇 %가 우리를 거쳐 사고 가입하는지', (2, 2), 'next'),
    ('그다음 ②', '입주 1년, 사는 동안 관리', '하자 점검, 에어컨 세척, 작은 수리를 이사 때 쓴 업체에 다시 맡긴다',
     '입주 6개월 안에 다시 문의하고, 2년 차에도 쓰는지', (3, 3), 'next'),
    ('이어서 ③', '다음 이사', '계약 만기일을 알고 있어 다음 이사를 먼저 챙긴다(매물 중개는 안 함)',
     '만기 알림에 답하고, 다음 이사도 맡기는지', (4, 4), 'next'),
]
OPTION = '보험과 매물은 3년 뒤에 본다. 위 단계가 숫자로 증명되고 대리점·중개사 제휴 조건이 확인되면 연다(지금 매출 숫자 없음)'


def s13_roadmap():
    s = content('EXPANSION · 로드맵', '지현네가 이사하고 사는 순서대로, 한 단계씩 넓힌다',
                '다음 단계는 앞 단계 숫자가 나와야 연다. 그래서 연도를 못 박지 않았다',
                '출처: 국토교통부 「2025년도 주거실태조사」(원문) · Porch Group Media 이사 가구 설문(2021·2016, 업체 설문, 국내 실측 없음) · 아정네트웍스 감사보고서 2025(DART) · 무빙패스·하이마트 보도. '
                '페르소나는 v2 덱 9장 지현을 전세로 바꾼 예시. ① 이후는 가설, 게이트는 당사 설계')
    # 페르소나 줄
    box(s, L, 1.58, W, 0.3, DARK)
    text(s, L + 0.14, 1.58, 0.8, 0.3, PERSONA[0], 10, True, WHITE, anchor=MSO_ANCHOR.MIDDLE)
    text(s, L + 0.85, 1.58, 4.6, 0.3, PERSONA[1], 8, False, GREY1, anchor=MSO_ANCHOR.MIDDLE)
    text(s, L + 5.2, 1.58, W - 5.34, 0.3, '전세 가구 절반(49.9%)이 최근 2년 안에 이사했고, 임차 평균 거주는 3.7년', 7.5, True, LAV, PP_ALIGN.RIGHT, MSO_ANCHOR.MIDDLE)
    # 시간 축 + 장면
    n = len(SCENES); cw = W / n; ay = 2.33
    line(s, L, ay, R - 0.1, ay, GREY1, 1.5)
    box(s, R - 0.16, ay - 0.08, 0.16, 0.16, GREY1, MSO_SHAPE.ISOSCELES_TRIANGLE).rotation = 90
    for i, (when, scene) in enumerate(SCENES):
        cx = L + i * cw + cw / 2
        box(s, cx - 0.06, ay - 0.06, 0.12, 0.12, ACC if i < 2 else DARK, MSO_SHAPE.OVAL)
        text(s, L + i * cw, 1.96, cw, 0.18, when, 8.5, True, INK, PP_ALIGN.CENTER)
        text(s, L + i * cw, 2.43, cw, 0.18, scene, 6.5, False, SUB, PP_ALIGN.CENTER)
    # 단계 카드
    for (tag, name, do, gate, (a, b), kind) in ROADMAP:
        x = L + a * cw + 0.04; w = (b - a + 1) * cw - 0.08; y, h = 2.7, 1.62
        now = kind == 'now'
        box(s, x, y, w, h, ACC if now else LIGHT)
        fc = WHITE if now else INK; sc = LAV if now else SUB; ac = WHITE if now else ACC
        text(s, x + 0.1, y + 0.07, w - 0.2, 0.16, tag, 7, True, sc if now else ACC)
        text(s, x + 0.1, y + 0.25, w - 0.2, 0.24, name, 10.5 if now else 9.5, True, fc)
        text(s, x + 0.1, y + 0.55, w - 0.2, 0.42, do, 6.5, False, fc if now else SUB, spacing=1.0)
        line(s, x + 0.1, y + 1.0, x + w - 0.1, y + 1.0, LAV if now else LINE)
        text(s, x + 0.1, y + 1.04, w - 0.2, 0.16, '이 숫자가 나오면 다음으로', 6, True, sc if now else MUTE)
        text(s, x + 0.1, y + 1.21, w - 0.2, 0.38, gate, 7, True, ac, spacing=1.0)
    # 커머스·가입 정직한 표시 + 고리
    text(s, L, 4.34, W * 0.76, 0.24, '① 근거: 미국 이사 가구 40~51%가 가구·가전 구매, 48%가 새 인터넷 업체를 찾음(업체 설문) · 아정당 매출 2,195.7억·영업이익 166.1억 원(DART)\n'
         '① 오늘의집 무빙패스와 하이마트가 이미 이사 고객을 잡고 있다. 우리는 그 집의 배송일과 크기에 맞춰 사게 한다', 6.5, True, SUB, spacing=1.0)
    text(s, L + W * 0.76, 4.34, W * 0.24, 0.24, '③ 다음 집에서\n다시 이사 일정부터', 7, True, ACC, PP_ALIGN.RIGHT, MSO_ANCHOR.MIDDLE, spacing=1.0)
    box(s, L, 4.63, W, 0.25, None, line=GREY1, dash=True)
    text(s, L + 0.12, 4.63, W - 0.24, 0.25, OPTION, 7.5, True, SUB, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)


def s14_precedents():
    s = content('EXPANSION · 선례', '이사만 붙잡은 회사는 작게 끝났고, 큰 회사는 입구가 달랐다',
                '그래서 우리는 이사 날짜보다 그 집의 일정과 조건을 쥐고 다음 일로 넘어간다',
                '출처: Updater ASX 공시(2018-01-30, 1건당은 당사 계산), AppFolio 10-K FY2024, Porch 10-K FY2025(보험 서비스 매출 ÷ 연결 매출 4억 8,240만 달러), Frontdoor 10-K FY2023(직접 가입 채널), '
                'KE Holdings 2025 실적 공시, 아정네트웍스 감사보고서 2025(DART). 회사 매출이지 시장 크기는 아님')
    # 왼쪽: 반대 근거
    lw = 3.05
    text(s, L, 1.6, lw, 0.2, '먼저 말할 반대 근거: 이사가 본업인 회사', 9, True, WARN)
    for i, (co, big, d, src) in enumerate(PRECEDENTS_SMALL):
        y = 1.86 + i * 1.08
        box(s, L, y, lw, 1.0, LIGHT)
        text(s, L + 0.14, y + 0.07, lw - 0.28, 0.2, co, 9, True, INK)
        text(s, L + 0.14, y + 0.28, lw - 0.28, 0.36, big, 17, True, SUB)
        text(s, L + 0.14, y + 0.64, lw - 0.28, 0.3, d, 7, False, SUB, spacing=1.0)
        text(s, L + lw - 1.6, y + 0.08, 1.48, 0.16, src, 6, False, MUTE, PP_ALIGN.RIGHT)
    # 오른쪽: 넓힌 회사
    rx = L + lw + 0.15; rw = R - rx; pw = (rw - 0.08) / 2
    text(s, rx, 1.6, rw, 0.2, '넓힌 회사: 고객이 원래 지나가는 자리를 쥐었다', 9, True, ACC)
    for i, (co, how, num, src) in enumerate(PRECEDENTS_BIG):
        x = rx + (i % 2) * (pw + 0.08); y = 1.86 + (i // 2) * 1.08
        box(s, x, y, pw, 1.0, LIGHT)
        text(s, x + 0.12, y + 0.07, pw - 0.24, 0.2, co, 9, True, INK)
        text(s, x + 0.12, y + 0.27, pw - 0.24, 0.18, how, 6.5, False, SUB)
        text(s, x + 0.12, y + 0.48, pw - 0.24, 0.42, num, 8.5, True, ACC, spacing=1.0)
        text(s, x + pw - 1.3, y + 0.08, 1.18, 0.16, src, 6, False, MUTE, PP_ALIGN.RIGHT)
    bar_msg(s, 4.22, '이사 시점만 쥔 Updater는 1건에 약 1달러를 벌었다. 우리는 그 집의 일정과 조건을 쥔다', DARK, WHITE, 10, 0.42)


# ════════════════════════ 15~17. BM (추후 확정: 확장 논리 점검 뒤 숫자를 넣는다) ════════════════════════
def bm_skeleton(label, title, sub, slots, note=None):
    s = content(label, title, sub, 'BM 추후 확정. 확장 논리 점검 뒤 BM v4 빌더 값으로 숫자를 넣는다(사용자 2026-12-03)')
    box(s, R - 1.55, 0.36, 1.55, 0.26, WARN, MSO_SHAPE.ROUNDED_RECTANGLE)
    text(s, R - 1.55, 0.36, 1.55, 0.26, 'BM 추후 확정', 8, True, WHITE, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    n = len(slots); sw = (W - 0.08 * (n - 1)) / n
    for i, (k, d) in enumerate(slots):
        x = L + i * (sw + 0.08)
        box(s, x, 1.66, sw, 2.5, None, line=GREY1, dash=True)
        text(s, x + 0.15, 1.78, sw - 0.3, 0.3, k, 11, True, INK)
        text(s, x + 0.15, 2.15, sw - 0.3, 0.3, '숫자 자리', 18, True, LINE)
        text(s, x + 0.15, 2.6, sw - 0.3, 1.4, d, 8, False, SUB, spacing=1.05)
    if note: bar_msg(s, 4.38, note, LAV, ACC, 9.5)
    return s


def s15_bm():
    bm_skeleton('BUSINESS MODEL', '고객에게는 받지 않고, 일을 받은 업체와 판매자에게 받는다',
                '수수료는 업체 일이 끝난 뒤에 받는다',
                [('업체 수수료', '청소·부분시공 등 일이 끝난 뒤 받는 몫'), ('이사 연결', '허가 이사 업체 제휴, 개정 화물법 안에서 정함'),
                 ('커머스', '배송일·집 크기에 맞춘 구매의 판매자 수수료'), ('가입 연결', '인터넷·렌탈 가입·이전 연결 대가')],
                '수수료율·정액은 확장 논리 점검 뒤 확정')


def s16_unit():
    bm_skeleton('UNIT ECONOMICS', '이사 1건에서 처리비와 고객 확보비를 빼고도 돈이 남아야 한다',
                '남는 돈은 매니저 처리비와, 고객을 어디서 데려오느냐에 따라 갈린다',
                [('1건 매출', '업체 수수료 + 커머스 + 가입 연결'), ('처리비 뺀 몫', '매니저 1명이 한 달에 처리하는 건수가 좌우'),
                 ('광고로 온 고객', '확보비를 뺀 1건 몫'), ('제휴로 온 고객', '중개사·관리회사 제휴로 온 1건 몫')],
                '흑자 조건(제휴 비중 · 매니저 처리 건수 · 커머스 수수료)은 BM 확정 때 함께 넣는다')


def s17_3y():
    s = bm_skeleton('FINANCIALS', '3년 동안 적자가 얼마인지, 무엇이 맞으면 흑자가 되는지 보인다',
                    '매출과 영업손익, 흑자로 바뀌는 조건을 같이 적는다',
                    [('1년 차', '매출 · 영업손익'), ('2년 차', '매출 · 영업손익'), ('3년 차', '매출 · 영업손익 · 누적')],
                    '비교: 국내 주거·생활 플랫폼은 흑자까지 숨고 8년, 오늘의집 10년(DART)')
    return s


# ════════════════════════ 18~19. 출구 · 마무리 ════════════════════════
def s18_exit():
    s = content('EXIT', '이사 때 인터넷 가입을 받던 아정당이 약 3,000억 원에 팔렸다',
                '국내에선 같은 업계 플랫폼과 사모펀드가 사 갔고, 해외에선 집 거래 시점을 잡은 회사가 상장했다',
                '출처: 아정당 감사보고서(DART, 2025 매출·영업이익), 커넥트웨이브 인수 보도(2026-01, 이투데이·뉴스1·딜사이트), Porch SEC 공시(2020 SPAC), 시가총액은 2026-11-20 집계. '
                '호갱노노·한샘은 언론')
    big = [('아정당 → 커넥트웨이브(MBK 계열)', '약 3,000억 원', '기업가치 · 51%를 약 1,500억 원에 인수(2026.1)', '이사 시점 인터넷·렌탈 가입 · 2025 매출 2,196억 · 영업이익 166억'),
           ('Porch (미국)', '5.23억 달러', '2020 SPAC 상장 때 기업가치', '주택 검사관 소프트웨어로 고객을 얻고 보험으로 확장 · 시가총액 약 26.2억 달러(2026.11)')]
    bw = (W - 0.1) / 2
    for i, (co, num, d1, d2) in enumerate(big):
        x = L + i * (bw + 0.1)
        box(s, x, 1.64, bw, 2.1, DARK if i == 0 else LIGHT)
        fc = WHITE if i == 0 else INK; sc = GREY1 if i == 0 else SUB
        text(s, x + 0.2, 1.76, bw - 0.4, 0.22, co, 10, True, sc)
        text(s, x + 0.2, 2.05, bw - 0.4, 0.6, num, 30, True, fc)
        text(s, x + 0.2, 2.7, bw - 0.4, 0.2, d1, 8.5, True, fc)
        text(s, x + 0.2, 3.0, bw - 0.4, 0.6, d2, 8, False, sc, spacing=1.05)
    text(s, L, 3.88, W, 0.2, '국내 다른 출구', 9, True, SUB)
    for i, t in enumerate(['호갱노노 → 직방 (약 230억 원, 2018)', '한샘 27.7% → IMM PE (약 1.44조 원, 2021)']):
        x = L + i * (bw + 0.1)
        box(s, x, 4.12, bw, 0.4, LIGHT)
        text(s, x + 0.2, 4.12, bw - 0.4, 0.4, t, 9, True, INK, anchor=MSO_ANCHOR.MIDDLE)
    text(s, L, 4.6, W, 0.22, '사 가는 쪽은 같은 업계 플랫폼과 사모펀드다. 이사 고객을 가진 회사를 산다', 9.5, True, INK, PP_ALIGN.CENTER)


def s19_close():
    s = content('NEXT', '다음 6개월, 수도권 한 권역 10~15가구로 세 숫자를 증명한다',
                '고객이 편해지나, 우리가 감당하나, 돈이 남나에 숫자로 답한다',
                '목표 값은 첫 측정 뒤 정한다(가족 연락 수 기준값은 MVP 첫 면담·입주 예정자 설문으로 먼저 잼). 1건 공헌이익 목표 > 0, 처리 시간은 첫 5건 → 다음 10건 비교(출시 게이트)')
    proofs = [('01', '가족이 직접 한 업체 연락 수', '“전화 다섯 통 → 확인 한 번”을\n실제 숫자로', '목표: 첫 측정 뒤'),
              ('02', '일정 변경 1건 처리 시간', '바뀔 때 다시 맞추는 일이\n감당할 만한 비용인지', '첫 5건 → 다음 10건 감소'),
              ('03', '이사 1건 공헌이익', '1건에서 돈이 남는지', '0보다 크게')]
    pw = (W - 0.16) / 3
    for i, (n, k, d, t) in enumerate(proofs):
        x = L + i * (pw + 0.08)
        box(s, x, 1.64, pw, 1.7, LIGHT)
        circle_no(s, x + 0.15, 1.76, n, 0.3, 8.5)
        text(s, x + 0.15, 2.14, pw - 0.3, 0.3, k, 11.5, True, INK)
        text(s, x + 0.15, 2.48, pw - 0.3, 0.45, d, 8.5, False, SUB, spacing=1.05)
        box(s, x + 0.15, 2.96, pw - 0.3, 0.28, LAV, MSO_SHAPE.ROUNDED_RECTANGLE)
        text(s, x + 0.15, 2.96, pw - 0.3, 0.28, t, 8.5, True, ACC, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    box(s, L, 3.52, W, 1.25, DARK)
    text(s, L, 3.6, W, 0.22, 'ROOMOVE', 9, True, GREY1, PP_ALIGN.CENTER)
    text(s, L, 3.82, W, 0.5, '이사에서 시작해, 그 집의 다음 일까지 맡는다', 22, True, WHITE, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    text(s, L, 4.34, W, 0.36, '이사 일정, 입주 직후 구매와 가입, 사는 동안 관리, 다음 이사 순서로 넓힌다. 보험과 매물은 숫자로 증명한 뒤에 본다', 9.5, True, LAV, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)


# ════════════════════════ 부록 ════════════════════════
def a1_sources():
    s = content('APPENDIX · 출처', '숫자별 출처와 근거 강도',
                '공식 통계·공시는 원문 또는 원문을 인용한 보도로 확인, 업체 자료·예시는 그렇게 표시',
                '근거 파일: 리서치/주거 돈의 흐름 검증 2026-12-02, 왜 이사부터 2026-12-03, 이사 PROBLEM·SOLUTION 정의 2026-12-03, 솔루션 강조 설계 2026-12-03, VC 구조 시뮬레이션 2026-12-02(R1·R2·04)')
    rows = [('약 28조 원', '2', '가계동향조사 2025 연간 × 일반가구(국가데이터처)', '공식 통계 · 당사 계산'),
            ('숨고 4.7배 · 오늘의집 2.7배 · 한샘 −21.8%', '3', '감사보고서·공시(DART)', '공시'),
            ('온라인 가구 +2.5% · 가사서비스 −25.7%', '3', '온라인쇼핑동향 · 가계동향(국가데이터처)', '공식 통계'),
            ('경쟁 서비스 기능 ○△×', '4', '각 사 누리집·보도·Q&A(로그인 화면 미확인)', '업체 자료 · 당사 정리'),
            ('611.8만 명 · 20대 24.3%', '5', '국내인구이동통계 2025(언론 인용)', '공식 통계'),
            ('월세 58.2% · 전세 49.9%', '5', '2025년도 주거실태조사(언론 인용)', '공식 통계'),
            ('당근 검색 약 2배 · 전환 +73%', '5', '당근 보도자료(2024-10)', '회사 발표'),
            ('42개 중 28개 · 15곳 안팎 · 예약 시점', '6', '아정당 체크리스트 + 당사 집계', '업체 자료(약함)'),
            ('83.6%(36.7·26.5·20.4%)', '6', '주택산업연구원 입주전망(2026-06, 언론 인용)', '연구기관 조사'),
            ('80.9%', '7', '엠브레인 이사 조사(2019-12, 1,000명)', '설문(오래됨)'),
            ('25.2% · 26.4% · 24.9% · 20.5%', '7·10·11', '소비자원 자료 인용 보도', '언론(원문 확인 필요)'),
            ('603 → 785 → 961건', '7·11', '서울시 누리집', '공식 자료'),
            ('미국 이사 가구 40~51% 가구·가전 · 48% 인터넷', '13', 'Porch Group Media 2021·2016 설문', '업체 설문(국내 실측 없음)'),
            ('아정당 2,195.7억·166.1억 · 54.7%', '13·14', '아정네트웍스 감사보고서 2025(DART)', '공시'),
            ('Updater 1건 약 1달러 · MoveEasy 7,850만 달러', '14', 'ASX 공시 · AppFolio 10-K', '공시 · 당사 계산'),
            ('Porch 55% · Frontdoor 73% · KE 154억 위안', '14', 'SEC 10-K(FY2025·FY2023), KE 실적 공시', '공시'),
            ('아정당 약 3,000억·51%·2,196억', '18', 'DART · 인수 보도(2026-01)', '공시·언론'),
            ('숨고 8년 · 오늘의집 10년', '17', 'DART(기존 노트)', '공시')]
    cw = [3.3, 0.6, 3.37, 1.6]
    hdr = ['숫자', '장', '출처', '근거 강도']
    x = L
    for j, h in enumerate(hdr):
        text(s, x + 0.06, 1.58, cw[j], 0.16, h, 7, True, MUTE); x += cw[j]
    for i, r in enumerate(rows):
        y = 1.76 + i * 0.178
        if i % 2 == 0: box(s, L, y, W, 0.178, LIGHT)
        x = L
        for j, t in enumerate(r):
            if j == 1: t = pg(t)
            text(s, x + 0.06, y, cw[j] - 0.08, 0.178, t, 6.5, j == 0, INK if j == 0 else SUB, anchor=MSO_ANCHOR.MIDDLE); x += cw[j]


def a2_assumptions():
    s = content('APPENDIX · 계산식·예시', '덱에 쓴 계산식과 예시 가정',
                '계산은 공식 값끼리만 했고, 장면에 쓴 날짜·업체 수는 예시다',
                'BM 가정(수수료율·매니저 처리 건수·제휴 비중·확보비)은 BM 확정 때 이 장에 더한다')
    rows = [('28조 원 계산', '(가구·조명 1만 8천 + 가전 3만 4천 + 가전 수리·렌탈 1만 5천 + 가사서비스 1만 + 집 수리 2만 7천) = 월 10만 4천 원 × 12 × 일반가구 2,249.5만 = 약 28.1조 원. 반올림 오차 최대 ±0.7조', '당사 계산'),
            ('28조에서 뺀 것', '이사·중개보수·인테리어 공사(공식 금액 없음), 온라인 가구·가전 거래액(겹침), 건축물 유지·보수 13.8조(비주거 포함 전망치), 월세·관리비(주거비)', '원칙'),
            ('예시 가족', '수도권 아파트 → 아파트, 30대 부부·아이 1명. 이삿날 3/14(토), 잔금일 3/13(금) → 3/16으로 밀림. 맡길 일 5개(이사·입주청소·침대·소파 배송·인터넷 설치·에어컨 이전)', '예시'),
            ('‘업체 대여섯 곳’ · ‘전화 다섯 통’', '예시 가족의 맡길 일 수 기준. 실제 연락 수는 MVP에서 잰다', '예시'),
            ('순서 규칙', '청소는 짐 들어오기 전 · 인터넷·에어컨은 이사 당일 오후 · 가구 배송은 이사 다음 날 이후', '당사 설계'),
            ('MVP 범위', '수도권 한 권역 10~15가구. 앱이 초안을 만들고 매니저가 업체 확정·변경을 전화로 처리(예외만 사람)', '당사 계획'),
            ('지킬 선', '이사는 허가 업체와 제휴(개정 화물법: 플랫폼 등록제·건당 중개수수료 금지), 매물 중개는 하지 않음(공인중개사법), 보험은 대리점 제휴', '법 검토 필요')]
    for i, (k, d, t) in enumerate(rows):
        y = 1.62 + i * 0.46
        box(s, L, y, W, 0.42, LIGHT)
        text(s, L + 0.12, y, 1.9, 0.42, k, 8.5, True, INK, anchor=MSO_ANCHOR.MIDDLE)
        text(s, L + 2.05, y, 5.75, 0.42, d, 7.5, False, SUB, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
        text(s, R - 1.0, y, 0.9, 0.42, t, 7.5, True, ACC, PP_ALIGN.RIGHT, MSO_ANCHOR.MIDDLE)


def a3_check():
    s = content('APPENDIX · 확인 필요', '덱에 쓰기 전 확인하거나 MVP에서 채울 숫자',
                '숫자가 없는 칸은 비워 두고, 채우는 방법을 같이 적었다',
                '근거: 왜 이사부터 2026-12-03 6절, 솔루션 강조 설계 2026-12-03 6절, 이사 PROBLEM·SOLUTION 정의 6절')
    rows = [('가족이 이사 한 번에 연락한 업체 수', '7·9·10·19', '빈칸(예시 ‘대여섯 곳’)', '입주 예정자 설문 · MVP 첫 면담'),
            ('일정이 바뀌는 횟수와 그때 드는 돈', '7·10', '빈칸', '설문 · MVP 약속일 대비 실제일'),
            ('당일 추가 비용 평균 금액', '11', '빈칸', '소비자원 원문 · MVP 실측'),
            ('25.2%·26.4%·24.9%·20.5% 원문', '7·10·11', '언론 인용 값', '소비자원 원문 대조'),
            ('바뀐 일정을 맡는 국내 서비스 유무', '4·12', '공개 자료로 확인 안 됨', '무빙패스·짐싸·홈닉 앱 가입·고객센터 문의'),
            ('20대 이동률 24.3%, 전월세 신고 30일', '5·6', '언론 인용', '국가데이터처·법령 원문'),
            ('체크리스트 42개 중 28개·15곳', '6', '업체 자료 + 당사 집계', '설문 ‘직접 연락한 곳’'),
            ('가입 연결·보험·매물의 1건 몫', '13·15', '빈칸(매출 숫자 없음)', '통신·렌탈·법인보험대리점 제휴 조건, 법 검토'),
            ('국내 이사 가구의 가구·가전 구매·인터넷 가입률', '13', '빈칸(미국 업체 설문만)', '이사 1년 내 경험자 설문'),
            ('구매·가입 연결률 · 6개월 재문의율 · 만기 응답률', '13', '빈칸(가설)', 'MVP 가구 추적'),
            ('BM 숫자 전체(20~22장)', '15·16·17', 'BM 추후 확정', '확장 논리 점검 뒤 BM v4 빌더로'),
            ('MVP 목표 값(연락 수)', '12·19', '빈칸', '첫 측정 뒤 정함')]
    cw = [3.0, 1.05, 2.0, 2.82]
    hdr = ['숫자', '장', '지금', '채우는 방법']
    x = L
    for j, h in enumerate(hdr):
        text(s, x + 0.08, 1.58, cw[j], 0.18, h, 7.5, True, MUTE); x += cw[j]
    for i, r in enumerate(rows):
        y = 1.8 + i * 0.255
        box(s, L, y, W, 0.235, LIGHT)
        x = L
        for j, t in enumerate(r):
            if j == 1: t = pg(t)
            text(s, x + 0.08, y, cw[j] - 0.1, 0.235, t, 7, j == 0, INK if j == 0 else (WARN if j == 2 and '빈칸' in t else SUB), anchor=MSO_ANCHOR.MIDDLE); x += cw[j]


D = lambda *a: (lambda: divider(*a))
SLIDES = [s01_cover,
          D('01 · MARKET', '집 일을 이어 주는 회사가 커지고 있다', '왜 지금 이 시장인가'),
          s02_market, s03_shift, s04_gap,
          D('02 · WHY MOVING & PROBLEM', '왜 이사부터 시작하나', '이사는 2년마다 돌아오고, 그때마다 일정이 꼬인다'),
          s05_why_often, s06_why_tangled, s07_problem,
          D('03 · SOLUTION', '날짜 두 개만 넣으면 일정이 잡힌다', '하나가 밀려도 다시 전화할 일이 없다'),
          s08_solution, s09_before_after, s10_aha, s11_house, s12_why_us,
          D('04 · EXPANSION', '이사에서 시작해, 그 집의 다음 일까지 맡는다', '한 단계씩, 숫자로 증명하면서 넓힌다'),
          s13_roadmap, s14_precedents,
          D('05 · BUSINESS MODEL & EXIT', '돈을 버는 방법과 출구', 'BM 숫자는 확장 순서를 정한 뒤 채운다'),
          s15_bm, s16_unit, s17_3y, s18_exit, s19_close,
          a1_sources, a2_assumptions, a3_check]
for f in SLIDES: f()
prs.part.rename_slide_parts([sid.rId for sid in prs.slides._sldIdLst])
prs.save(OUT)
subprocess.run([sys.executable, os.path.join(HERE, 'deck_korean_wrap.py'), OUT], check=True)
print('saved', OUT, len(prs.slides))
