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
2026-12-03 저녁 반영(근거: 왜 이사부터 논리·보강, 이사 일정 조율 경쟁사 상세, 일정 조율 차별점, 반복매출 근거):
- WHY MOVING 3장(입구 비교 / 세입자 2년·검색·거래처 / 법이 날짜를 못 박음·집 정보), 빈자리 장 유형 비교표(+이사 업체 영구크린), 왜 우리 장(돈 받는 때·약관·차별점 3·자동화 범위),
  BM 장에 '업체 멤버십' 칸. 18장 로드맵은 확장 순서 재검토 중이라 손대지 않음(상위 지시). 부록 장 번호는 28장 기준 실제 번호
2026-12-03 밤 반영(29장, 근거: 리서치/커머스 대 반복매출 2026-12-03, 사용자 확정):
- 확장 순서: 이사 일정 → ① 입주 1년 관리 연결(업체 멤버십이 반복매출) → ② 커머스는 이삿날 맞춤 배송·설치 예약 제휴만 → ③ 다음 이사. 보험·매물 3년 뒤
- 18장 로드맵 게이트 사슬, 19장 '왜 관리부터'(오늘의집 16.2%·2,315억, 커머스 이익률 vs 숨고 25.3%), 숨고 영업이익 182.0억(DART), 영구크린 204.9억·14.6%
- 5장(사용자가 4장으로 옮김) 업계 강자 '집 전체' 확장 ↔ 20장 같은 그림에 ROOMOVE 줄(수미상관), 옛 9장(법·집 정보) 삭제
- 15장 새집 배치 시뮬레이션(v2 덱 20장 도식 재사용, 시연 화면) → 배치도 첨부 작업 지시. 솔루션·데모의 바뀌는 날짜는 '이삿날' 하나
- 헤드라인·부제·띠는 발표 말투 "~습니다", 발표자 노트는 ir_deck_v3_notes.py(노트 + md 함께 생성)
2026-12-03 밤 사용자 순서 변경: 3 시장 28조 → 4 업계 강자 본업에서 확장 → 5 WHY NOW 연결 회사 성장 → 6 빈자리(무브제뿐), 연결 문장도 이 순서로
2026-12-03 밤 사용자 지적("인테리어·인터넷 설치는?"): 일정표에 입주 전 인테리어(부분 시공) 넣고 인터넷 설치를 에어컨과 따로 한 줄로.
  순서 인테리어 → 입주청소 → 이사(오전) → 인터넷·에어컨(오후) → 가구·가전(다음 날), 업체 6곳(전화 여섯 통, 변경 5곳 + 대안 1곳)
2026-12-03 밤 사용자 지시("다른 ppt 장도 바꿔 달라"): 이사 때 맞추는 일을 덱 전체에서 같은 6가지(인테리어 시공·입주청소·이사·인터넷 설치·에어컨 설치·가구·가전 배송·설치)로.
  표지·구분 장 부제, 6장 인테리어 플랫폼 줄(집닥·오늘의집 시공, 근거: 경쟁사 조사 11-25·인테리어 시공 수수료 11-29), 8장 부제, 10장 '여섯 곳', 16장 차별점·자동 범위,
  18장 '지금' 카드에 인테리어 부분 시공·인터넷 설치(확장 단계 아님), 20장 ROOMOVE 줄, 22~23장 칸 이름(이사·인테리어 연결, 인터넷 설치·가입), 26장, 부록
2026-12-03 밤 사용자 지시(주거 라이프사이클 순환 도식): 20장 수미상관 다음 21장에 팀 덱 SPACE CYCLE 순환 도식(설문 5개 숫자·출처 그대로)을 다시 그리고
  단계마다 ROOMOVE가 하는 일과 여는 조건(지금 / ① 관리 / ② 커머스·인테리어 / ③ 다음 이사 / 매물·보험은 숫자 확인 뒤, 연하게)을 얹음.
  18장 ③·OPTION, 20장 ROOMOVE 줄, 26장 맺음, 04 구분 장 제목을 '다음 이사'에서 끝나지 않고 다시 집 구하기까지 한 바퀴로 맞춤(30장)
2026-12-03 팀 피드백 반영(사용자 "반영해봐", 35장. 솔루션 장 14~18은 그대로 둠, 사용자 정정):
  3장 소비자 이유(집이 복잡해짐 → 맡김 → 집에 쓰는 돈), 5장 강자마다 '빈 곳' 칸, 9장 WHY MOVING 01 '공간 변화가 모이는 때가 이사',
  19장 다리 장(이사 때 모이는 정보 → 다음 일 1:1, 확장 구분 장 앞), 24장 순환 도식에 '이사 때 만든 배치도를 다시 씀', 25장 CJ가 아직 없는 주거 시장,
  31장 가설과 확인 방법(NEXT 앞), 정체성 한 줄(IDENTITY)을 표지·맺음에 같게, BM 수익원 순서를 이사 때 → 입주 뒤로.
  리서치 근거: 리서치/팀 피드백 대응 근거 2026-12-03.md(1절 CJ 표, 2절 그룹 활용, 3절 가격)
2026-12-03 팀 피드백("6p 강자들의 구멍이 안 보임" → 사용자 "시장에서 말해야"): 5장 주인공을 확장에서 구멍으로.
  5장 헤드라인 '강자들은 모두 넓히고 있지만, 다른 업체 일정은 맞추지 않습니다', 표 회사 × 맡는 것 × '다른 회사 업체와 일정 맞추기'(모든 줄 빨간 ×),
  확장 연표는 '넓혀 온 길' 작은 칸으로. 7장은 같은 × 칸을 이어 받아 연결 플랫폼·이사 서비스(숨고 포함)만, 강자(오늘의집·홈닉)는 5장으로 나눔.
  시장 좁히기 점검(산업분석 애널리스트) 결과가 오면 5·7장 숫자·문장을 다시 맞춤
2026-12-03 밤 상위 지시 3건: (1) 시장 좁히기 점검 반영(7장 MoveAI·29곳 중 0곳, 4장 업체 수 1.5배, 6장 숨고·아정당, 다리 장 '이삿날 하루에 묶임')
  (2) 장 순서: 시장 → 02 PROBLEM(지현네 = 옛 WHY MOVING 03 합침 → 문제) → SOLUTION → 04 EXPANSION 첫머리에 다리 2장(공간 변화, 이사 때 모이는 정보) → 확장 → BM.
      옛 시작점 비교(WHY MOVING 02)는 부록 앞(32장). 7장 띠가 바로 지현네 문제로 이어지게 하려고 본문에서 뺌
  (3) 레드팀 고칠 문장(VC 구조 시뮬레이션 11 5-5절) + BM 장 숫자(산출물/charts/ROOMOVE IR BM v3 장표값 2026-12-03, 모두 당사 추정)
2026-12-03 밤 최종 통합(사용자 "일어나면 바로 발표할 수 있게"): 구분 장·영어 라벨 빼고 헤드라인과 띠로 이어지는 흐름, 소비자 말(리서치/소비자 언어 2026-12-03),
  논리 점검(없다 → 찾지 못했다, 가장 많은 → 이삿날 하루에 몰림, 데이터 → 배치·설비·시공 기록과 업체 약속 기록, IoT 연동·중개사 제휴), 근거 점검 정정값(34곳·20배·770억·HomeServe·29%),
  BM v5(장표값 2026-12-03) + LTV 장, 출구·시작점 비교는 부록, 구분 장 다섯은 맨 끝 '보관 장표'. 노트는 ir_deck_v3_notes.py(함수 이름 기준)
2026-12-03 사용자 "흐름에 맞게 간지를 넣어서 수정해 봐": 전환점 다섯 곳에 문장형 간지(01 집에 쓰는 돈… ~ 05 돈 버는 방법과 다음 6개월),
  보관의 옛 구분 장 다섯은 지움, 맨 끝에 내부 확인용 '발표 흐름 한눈에'(38장: 본문 31·부록 5·보관 1·내부 1)
2026-12-03 상위 지시(사용자): 3장 '집은 손이 더 가는데' 보강(근거: 리서치/집 관리 복잡해짐 근거 2026-12-03). LG 구독 2조 → 건조기 12%→46%(한국갤럽)·코웨이 647만→824만(DART),
  '관리는 더 복잡해졌습니다' 줄(인테리어 피해구제 467→795건, 에어컨 청소 놓침 61.6% 숨고 자체 조사), 맞벌이 78% 시간 부족, 띠 '맡길 업체는 늘었지만 날짜는 가족이 맞춥니다'.
  사용자가 창에서 고친 표지 한 줄('스캔 한번이면 이사가 해결됩니다.')과 간지 04('이사에서 시작해, 사는 동안과 다음 집까지 맡습니다')를 빌더에 반영,
  매물은 '숫자 확인 뒤·3년 차' 선택지에서 빼고 ③ 다음 이사 때 중개사 제휴로(직접 중개 안 함). 보험·기기 연동만 숫자 확인 뒤
2026-12-03 사용자 "NeedUs 액션플랜도 넣어 주면 BM 설명할 때 좋겠다": BM 수익원 장 뒤에 액션 플랜 1장(s15a_action, 시기 5칸 × 할 일·매출 줄·게이트·사람).
  값은 5년 BM 단순판(기본안). 맺음 장은 첫 칸(다음 6개월) 상세로 역할을 나눔. 39장(본문 32·부록 5·보관 1·내부 1)
2026-12-03 사용자 "12-01 코멘트 대조 9개 다 넣어도 될 것 같다"(리서치/12-01 장표 코멘트 대조 2026-12-03): 표지 '한 번', 9장 첫 시장 가구 수(350만 → 35만 → 3,510건),
  10장 지현네 말 '맡길 업체는 넘치는데…', 16장 무브제 칸에 매니저 처리량(월 20 → 120건, 5년 단순판), 19장 자기 부정·내부 참조 각주 정리(15·20·23장 각주 포함),
  22장 강자 연표 반복 제거(ROOMOVE 줄만 크게), 28장 매니저비 한 줄(120건이면 1건 약 1.9만 원), 31장 가설 01 면담 10명·02 흑자 조건 확인,
  32장 요청 줄(6개월 약 2억 원, 리서치/시뮬레이션/MVP 6개월 예산 2026-12-03)과 되받는 말, 부록 끝 팀 역할 1장(a4_team, 이름·경력 빈칸). 40장
2026-12-03 사용자 '미국 사례는 빼 줘도 될 듯': 7장 표에서 'AI 대행(미국) MoveAI·KallyAI' 줄 삭제(5줄, 줄 높이로 간격 정리), 7장 부제·31장 가설 01의 '국내외 34곳' → '조사한 국내 서비스 중',
  해외 사례는 발표 노트 VC 질문과 부록 출처(33장)에만 둠
사용: python build_ir_deck_v3.py [원본 v2.pptx] [출력 v3.pptx]"""
import sys, copy, os, subprocess
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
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
PLAN_SHAPES = [copy.deepcopy(sh._element) for k, sh in enumerate(_slides[19].shapes) if 4 <= k <= 24]   # v2 20장 배치 시뮬레이션 도식(평면도·범례)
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
# 부록 '장' 칸은 함수 이름으로 적고 pages()가 실제 장 번호로 바꾼다(2026-12-03 밤 최종 순서, 맨 아래 SLIDES)


# 정체성 한 줄(2026-12-03 밤 상위 확정 + 소비자 언어): 사용자 의도 '이사로 시작해 주거 라이프사이클 전체'를 소비자 말로.
# '라이프사이클' → '집 구할 때부터 다음 이사까지'(리서치/소비자 언어 2026-12-03 5절). 표지 위·맺음 같은 문장
IDENTITY = ('이사에서 시작해,', '집 구할 때부터 다음 이사까지 맡는 홈매니저입니다')


def divider(no, title, sub):
    """v2 덱 구분 장(검정 바탕 · 'ROOMOVE' · 번호·영문 섹션 · 큰 제목 · 부제)을 그대로 복제해 글만 바꾼다."""
    sl = prs.slides.add_slide(DIV_LAYOUT)
    for ph in list(sl.placeholders): ph._element.getparent().remove(ph._element)
    if DIV_BG is not None: sl._element.cSld.insert(0, copy.deepcopy(DIV_BG))
    for el in DIV_SHAPES: sl.shapes._spTree.append(copy.deepcopy(el))
    texts = [sh for sh in sl.shapes if sh.has_text_frame]
    set_text(texts[1], no); set_text(texts[2], title); set_text(texts[3], sub)
    return sl


def archive_tag(sl, dark=False):
    """보관 장표 표시(장 상단 왼쪽). 본문에서 뺀 장을 지우지 않고 맨 끝에 모을 때 붙인다(2026-12-03 사용자)."""
    box(sl, 0.3, 0.12, 1.9, 0.26, WARN, MSO_SHAPE.ROUNDED_RECTANGLE)
    text(sl, 0.3, 0.12, 1.9, 0.26, '보관 · 본문에서 뺀 장', 8, True, WHITE, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)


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


BODY_LABELS = False   # 2026-12-03 밤 사용자 "유기적인 흐름": 본문 장 상단 영어 섹션 라벨을 뺀다(부록·보관만 라벨)


def content(label, title, sub, src):
    if not BODY_LABELS and not label.startswith(('부록', '보관', '내부')): label = None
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
DAYS = list(range(10, 16))        # 솔루션 일정표 날짜축(인테리어 시공 기간이 보이게 3/10~15, 2026-12-03)
DAYS_DEMO = list(range(10, 19))   # 데모: 이삿날이 3/14 → 3/17로 밀린 뒤까지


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


def gantt(sl, x, y, w, rows, lab_w=0.62, rh=0.21, size=6.5, axis=8, days=None):
    """rows: (이름, 시작일, 길이(일), 색). 시작일 14.5 = 14일 오후. 위에 날짜 축(days)."""
    days = days or DAYS
    gw = w - lab_w; dw = gw / len(days)
    for k, d in enumerate(days):
        text(sl, x + lab_w + k * dw, y, dw, 0.14, str(d), axis * 0.8, False, MUTE, PP_ALIGN.CENTER)
    line(sl, x + lab_w, y + 0.16, x + w, y + 0.16)
    for i, (nm, d0, ln, c) in enumerate(rows):
        yy = y + 0.21 + i * rh
        text(sl, x, yy, lab_w - 0.04, rh - 0.03, nm, size, True, WARN if c == WARN else INK, anchor=MSO_ANCHOR.MIDDLE)
        box(sl, x + lab_w + (d0 - days[0]) * dw + 0.01, yy + 0.02, max(ln * dw - 0.02, 0.04), rh - 0.07, c)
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


# 일정 순서(사용자 2026-12-03): 인테리어 시공 → 입주청소(시공 뒤, 짐 전) → 이사(오전) → 인터넷·에어컨 설치(당일 오후, 따로) → 가구·가전(다음 날)
# 맡길 일 6개: 인테리어(부분 시공)·입주청소·이사·인터넷·에어컨·가구·가전 배송 → 요청서 6곳, 이삿날 밀리면 변경 5곳 + 청소 대안 1곳
PLAN = [('인테리어', 10, 3, DARK), ('입주청소', 13, 1, DARK), ('이사 오전', 14, 0.5, DARK), ('인터넷', 14.5, 0.5, DARK),
        ('에어컨', 14.5, 0.5, DARK), ('가구·가전', 15, 1, DARK)]
MOVED = [('인테리어', 13, 3, ACC), ('청소 불가', 16, 1, WARN), ('이사 →17', 17, 0.5, ACC), ('인터넷', 17.5, 0.5, ACC),
         ('에어컨', 17.5, 0.5, ACC), ('가구·가전', 18, 1, ACC)]


# ════════════════════════ 1. 표지 ════════════════════════
def s01_cover():
    for sh in COVER.shapes:
        if not sh.has_text_frame: continue
        t = sh.text_frame.text
        if t.startswith('CJ 사내벤처'): set_text(sh, 'CJ 사내벤처 IR Deck · V3')
        elif t == '나의 집을 이해하는 홈매니저':
            set_text(sh, '스캔 한 번이면 이사가 해결됩니다.', 24)   # 사용자가 창에서 직접 고침(2026-12-03 두 번째, 이전 '이삿날만 넣으면, / 모든 게 자동으로 처리되는 루무브')
        elif t in ('AI 주거라이프사이클 플랫폼', 'AI 기반 공간 솔루션 및 주거 커머스'):
            set_text(sh, IDENTITY[0], 13)   # 두 줄로 나눠 오른쪽 도식과 안 겹치게. 맺음 장과 같은 정체성 한 줄
            p2 = copy.deepcopy(sh.text_frame.paragraphs[0]._p); sh.text_frame._txBody.append(p2)
            sh.text_frame.paragraphs[1].runs[0].text = IDENTITY[1]
            sh.top = Inches(3.05)


# ════════════════════════ 2~4. 크게 본다 ════════════════════════
# 3장 소비자 이유(팀 피드백 2026-12-03). 근거: 리서치/집 관리 복잡해짐 근거 2026-12-03.md(사용자 "집은 손이 더 가고 관리가 더 복잡해졌다는 내용을 더 넣고 싶다").
# 사실로 쓰는 것: 집이 낡음(30.6%), 관리할 가전이 늚(건조기 보유 12%→46% 한국갤럽, 코웨이 국내 관리 계정 647만→824만 DART),
# 관리가 복잡해짐(인테리어 피해구제 467→795건 소비자원, 에어컨 청소 놓침 61.6%·1위 이유 일정 맞추기 숨고 자체 조사), 돌볼 시간이 부족(맞벌이 48.6%, 맞벌이 부부 78% 시간 부족 생활시간조사).
# 가정관리 '시간'은 2019→2024 그대로라 '시간이 줄었다'는 통계로 말하지 않고 '시간이 부족하다' 응답으로 받침. LG 구독 2조는 뺌(1인 가구 36.6%는 노트로).
# '맡기고 싶어도 못 맡긴다'는 가설로 표시하고 반대 근거(−25.7%, 78.4%)를 함께 둠
WHY_SPEND = [  # (번호, 제목, 장면, 숫자, 숫자 설명)
    ('01', '집이 낡았습니다', '보일러, 배관, 창호를 손볼 때가 된 집이\n늘었습니다',
     '30.6%', '30년 넘은 주택 비율(약 618만 호, 2025)\n2021년에는 21.1%'),
    ('02', '관리할 가전이 늘었습니다', '건조기 있는 집이 5년 전엔 열에 하나,\n이젠 둘에 하나입니다',
     '12% → 46%', '의류건조기 보유율(2020 → 2025, 한국갤럽)\n코웨이 국내 관리 계정 647만 → 824만(2021 → 2026)'),
    ('03', '돌볼 시간은 줄었습니다', '부부가 모두 일하거나 혼자 살면\n평일에 기사님 올 시간을 맞추기 어렵습니다',
     '48.6%', '맞벌이 가구 비율, 역대 최고(2025 하반기)\n맞벌이 부부 78%가 "시간이 부족하다"(2024)'),
]
WHY_HARD = [  # 관리가 복잡해진 장면(숫자, 설명)
    ('467 → 795건', '인테리어 피해구제, 2년 새 1.7배(2023 → 2025, 한국소비자원). 절반 넘게 하자 보수 불만'),
    ('61.6%', '에어컨 청소 때를 놓친 적 있음. 가장 큰 이유는 "원하는 일정 맞추기 어려움"(숨고 고객 610명, 업체 자체 조사)'),
]


JOBS6 = ['인테리어', '입주청소', '이사', '인터넷', '에어컨', '가구·가전']


def job_strip(s, y, caption, subs, style):
    """집 일 6가지 띠. style: 'grey'(모두 같은 회색) / 'split'(강자별로 쪼개짐, 빈 칸은 점선) / 'warn'(바뀌면 다시 연락)."""
    cw0 = 1.45; g = 0.06; cw = (W - cw0 - g * 5) / 6; h = 0.36
    text(s, L, y, cw0 - 0.1, h, caption, 8, True, WARN if style == 'warn' else ACC, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
    for k, (job, sub) in enumerate(zip(JOBS6, subs)):
        x = L + cw0 + k * (cw + g)
        if style == 'grey': fill, ln, fc, sc = LIGHT, None, INK, SUB
        elif style == 'warn': fill, ln, fc, sc = WHITE, WARN, INK, WARN
        else: fill, ln, fc, sc = (LAV, None, ACC, SUB) if sub else (WHITE, GREY1, MUTE, MUTE)
        box(s, x, y, cw, h, fill, MSO_SHAPE.ROUNDED_RECTANGLE, line=ln, dash=style == 'split' and not sub)
        text(s, x, y + 0.03, cw, 0.17, job, 7.5, True, fc, PP_ALIGN.CENTER)
        text(s, x, y + 0.19, cw, 0.15, sub or '맡는 강자 없음', 6, False, sc, PP_ALIGN.CENTER)


def s02a_why_spend():
    s = content('MARKET · 고객의 집', '집은 손이 더 가는데, 돌볼 시간은 줄었습니다',
                '집은 낡고 관리할 가전은 늘었는데, 맞벌이 부부 78%는 시간이 부족하다고 답합니다',
                '출처: 인구주택총조사 2021·2025, 한국갤럽 마켓70(2025, 응답자 가구 내 보유율), 코웨이 3분기보고서(DART, 9월 말), 한국소비자원(2026-10), 숨고 고객 조사(2026-04, 업체 자료), '
                '맞벌이 가구 통계(뉴시스 2026-06), 2024 생활시간조사, 가계동향조사 2025, 오픈서베이(2026-05). 세부는 부록·노트. 가설은 설문으로 확인 예정')
    n = len(WHY_SPEND); g = 0.32; cw = (W - g * (n - 1)) / n; y0 = 1.55
    for i, (no, ttl, scene, big, d) in enumerate(WHY_SPEND):
        x = L + i * (cw + g); last = i == n - 1
        box(s, x, y0, cw, 1.62, ACC if last else LIGHT)
        fc, sc = (WHITE, LAV) if last else (INK, SUB)
        circle_no(s, x + 0.15, y0 + 0.09, no, 0.3, 8.5, WHITE if last else ACC)
        if last: text(s, x + 0.15, y0 + 0.09, 0.3, 0.3, no, 8.5, True, ACC, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
        text(s, x + 0.55, y0 + 0.09, cw - 0.65, 0.3, ttl, 12, True, fc, anchor=MSO_ANCHOR.MIDDLE)
        text(s, x + 0.15, y0 + 0.45, cw - 0.3, 0.36, scene, 8, False, sc, spacing=1.0)
        line(s, x + 0.15, y0 + 0.86, x + cw - 0.15, y0 + 0.86, LAV if last else LINE)
        text(s, x + 0.15, y0 + 0.89, cw - 0.3, 0.38, big, 22 if last else 19, True, fc)
        text(s, x + 0.15, y0 + 1.28, cw - 0.3, 0.32, d, 6.8, False, sc, spacing=1.0)
        if i < n - 1:
            box(s, x + cw + 0.06, y0 + 0.74, 0.2, 0.26, ACC, MSO_SHAPE.RIGHT_ARROW)
    # 관리가 복잡해진 장면 한 줄(뒤의 '날짜 맞추기' 문제로 넘어가는 다리)
    y = 3.25; h = 0.38; cw0 = 1.45; hw = (W - cw0 - 0.06) / 2
    text(s, L, y, cw0 - 0.1, h, '관리는 더\n복잡해졌습니다', 8, True, WARN, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
    for k, (big, d) in enumerate(WHY_HARD):
        x = L + cw0 + k * (hw + 0.06)
        box(s, x, y, hw, h, WHITE, MSO_SHAPE.ROUNDED_RECTANGLE, line=WARN)
        text(s, x + 0.1, y, 1.3, h, big, 10.5, True, WARN, anchor=MSO_ANCHOR.MIDDLE)
        text(s, x + 1.35, y, hw - 1.42, h, d, 6.5, False, INK, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
    job_strip(s, 3.71, '업종마다 따로\n부르는 업체 여섯 곳', ['부분 시공', '입주 전', '포장이사', '설치·이전', '설치·세척', '배송·설치'], 'grey')
    # 가설(사실 아님) + 반대 근거
    box(s, L, 4.13, W, 0.34, None, line=ACC, dash=True)
    text(s, L + 0.14, 4.13, 0.9, 0.34, '팀 가설', 8.5, True, ACC, anchor=MSO_ANCHOR.MIDDLE)
    text(s, L + 0.95, 4.13, 4.0, 0.34, '맡기고 싶어도 비싸고, 믿을 곳을 몰라 못 맡깁니다', 10, True, INK, anchor=MSO_ANCHOR.MIDDLE)
    text(s, L + 5.0, 4.13, W - 5.12, 0.34, '반대 근거: 2025년 가사서비스 지출 −25.7%, 청년 1인 가구가\n가사도우미를 안 쓰는 이유 78.4%가 비용(업체 설문)', 7, False, SUB, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
    bar_msg(s, 4.53, '맡길 업체는 늘었지만 날짜는 가족이 맞춥니다. 그럼 한 집은 1년에 집에 얼마를 쓸까요', DARK, size=10, h=0.34)


# 4장 시장 규모(2026-12-03 멘토 "시장 규모를 더 직관적으로, 와닿게" → 사용자): 한 가구 1년 지출로 쪼개 보여 준다.
# 근거: 리서치/시장 규모 보강 2026-12-03.md. 헤드라인은 가장 단단한 공식 값(월 10만 4천 원 × 12 = 약 125만 원, 전국 약 28조 원).
# 공식 통계 항목은 실선, 공식 금액이 없는 이사·중개보수·인테리어 공사는 점선 + '당사 추정'(가운데 값, 전국 ÷ 일반가구 2,249.5만).
# 합계 약 184만 원(약 41조 원, 범위 153만~216만 원)은 '당사 추정 포함'으로만 크게 쓴다(공식 값처럼 보이지 않게).
# 이사비는 9장 첫 시장과 같은 '한 해 이사 약 350만 세대'로 계산. 입주청소는 가사서비스 안에 있다고 보고 더하지 않음(겹침).
HOUSE_SPEND = [  # (항목, 소비자가 아는 예, 1년 만 원, 전국 조 원, 공식 여부)
    ('가구·가전', '소파, 침대, 냉장고, 세탁기', 62.4, 14.1, True),
    ('집 수리', '도배, 바닥, 수선 자재', 32.4, 7.3, True),
    ('가전 수리·렌탈', '정수기 렌탈, 가전 수리', 18.0, 4.0, True),
    ('청소·가사 도우미', '청소 대행, 가사도우미', 12.0, 2.7, True),
    ('인테리어 공사', '욕실·주방 공사, 리모델링', 32.9, 7.4, False),
    ('중개보수', '집 구할 때 부동산 수수료', 15.6, 3.5, False),
    ('이사', '포장이사, 에어컨 이전', 11.1, 2.5, False),
]


def s02_market():
    s = content('MARKET', '한 집이 1년에 집에 쓰는 돈은 약 125만 원, 전국으로 약 28조 원입니다',
                '휴대폰·인터넷 요금(1년 120만 원)만큼 쓰고, 이사·중개보수·인테리어 공사까지 더하면 약 184만 원입니다',
                '출처: 실선은 가계동향조사 2025(국가데이터처) 가구당 월 10만 4천 원 × 12 = 약 125만 원, × 일반가구 2,249.5만 = 약 28조 원(당사 계산). '
                '점선은 당사 추정(전국 ÷ 일반가구): 이사 = 350만 세대 × 업체 이용 90% × 1회 72만 원 + 에어컨 이전, 중개보수 = 거래 건수 × 법정 상한요율 × 80%, '
                '인테리어 공사 = 연구기관 11조(2017) − 집 수리와 겹치는 몫. 몇 년에 한 번 드는 돈을 모든 가구에 나눈 평균. 계산식은 부록 ' + pages('a2_assumptions') + '장')
    for ph in s.placeholders:   # 헤드라인이 한 줄에 들어가게(약 40자) 이 장만 19pt
        if ph.placeholder_format.idx == 0:
            for r in ph.text_frame.paragraphs[0].runs: r.font.size = Pt(19)
        if ph.placeholder_format.idx == 3:   # 계산식 세 줄이 ROOMOVE 표시와 안 겹치게 띠 바로 아래로 올림
            for r in ph.text_frame.paragraphs[0].runs: r.font.size = Pt(7.5)
            l, w, h = ph.left, ph.width, ph.height   # 상속 위치를 먼저 읽어 그대로 박아 둔 뒤 위만 바꿈
            ph.left, ph.width, ph.height, ph.top = l, w, h, Inches(4.84)
    # 왼쪽: 큰 숫자 두 개(공식 → 당사 추정 포함)
    lw = 2.85
    text(s, L, 1.58, lw, 0.2, '2025년, 한 집이 1년에', 9.5, True, SUB)
    text(s, L, 1.8, lw, 0.6, '약 125만 원', 34, True, INK)
    text(s, L, 2.4, lw, 0.34, '공식 통계(실선 네 칸)\n전국으로 약 28조 원', 8, False, SUB, spacing=1.0)
    box(s, L, 2.82, lw, 1.0, None, line=ACC, dash=True, lw=1.25)
    text(s, L + 0.12, 2.87, lw - 0.24, 0.2, '이사·중개보수·인테리어 공사까지 더하면', 7.5, True, ACC)
    text(s, L + 0.12, 3.07, lw - 0.24, 0.48, '약 184만 원', 26, True, ACC)
    text(s, L + 0.12, 3.53, lw - 0.24, 0.26, '당사 추정 포함, 범위 153만~216만 원\n전국으로 약 41조 원(범위 34조~49조)', 6.5, False, SUB, spacing=1.0)
    box(s, L, 3.9, lw, 0.4, LAV)
    text(s, L + 0.1, 3.9, lw - 0.2, 0.4, '이 돈을 받는 업체도 4년 새 약 1.5배\n실내장식 +50.2%, 가전 수리 +50.0%(2018→2022)', 6.8, True, ACC, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
    # 오른쪽: 한 집의 1년 지출을 소비자가 아는 항목으로 쪼갠 막대(만 원)
    x0 = 3.65; tw = R - x0; lab = 1.55; vmax = 62.4; bwmax = tw - lab - 0.95
    text(s, x0, 1.58, tw, 0.2, '한 집의 1년, 어디에 쓰나 (만 원)', 9, True, MUTE)
    text(s, R - 0.9, 1.58, 0.9, 0.2, '전국', 7, True, MUTE, PP_ALIGN.RIGHT)
    y = 1.82; rh = 0.3
    for i, (nm, ex, v, tot, official) in enumerate(HOUSE_SPEND):
        if i == 4:
            line(s, x0, y + 0.04, R, y + 0.04, GREY1)
            text(s, x0, y + 0.07, tw, 0.16, '공식 금액이 없어 28조에 빠진 돈(점선, 당사 추정)', 7, True, ACC)
            y += 0.25
        text(s, x0, y, lab - 0.05, 0.17, nm, 8.5, True, INK if official else ACC)
        text(s, x0, y + 0.155, lab - 0.05, 0.13, ex, 5.8, False, SUB)
        bw = bwmax * v / vmax
        if official: box(s, x0 + lab, y + 0.05, bw, rh - 0.11, DARK)
        else: box(s, x0 + lab, y + 0.05, bw, rh - 0.11, LAV, line=ACC, dash=True, lw=1)
        text(s, x0 + lab + bw + 0.06, y, 0.55, rh - 0.02, f'{v:.0f}만', 9.5, True, INK if official else ACC, anchor=MSO_ANCHOR.MIDDLE)
        text(s, R - 0.5, y, 0.5, rh - 0.02, f'{tot}조', 7, False, SUB if official else ACC, PP_ALIGN.RIGHT, MSO_ANCHOR.MIDDLE)
        y += rh
    bar_msg(s, 4.38, '이 돈을 두고 업계 강자들도 각자 본업에서 넓히고 있습니다')


def s03_shift():
    s = content('MARKET · WHY NOW', '업체를 이어 주는 플랫폼은 4년 새 최대 4.7배 컸습니다',
                '숨고와 아정당이 견적, 예약, 가입을 맡으며 컸고, 같은 때 물건을 파는 쪽은 제자리이거나 줄었습니다',
                '출처: 숨고·아정당(2021년 설립)·한샘(2025 잠정) 감사보고서(DART), 국가데이터처 「온라인쇼핑동향」(가구). 오늘의집 2.7배는 커머스·광고 성장이라 뺌. '
                '변화율은 당사 계산. 회사 매출이지 시장 크기는 아님. 가계의 가사서비스 지출은 2025년 −25.7%(3장 반대 근거, 부록)')
    text(s, L, 1.6, W, 0.2, '2021 → 2025 매출·거래액', 9.5, True, SUB)
    bars = [('숨고', '청소·수리 업체 견적 연결', 151.8, 719.8, 4.7, '4.7배', ACC), ('아정당', '이사 때 인터넷 가입 연결', 513.3, 2195.7, 4.28, '4.3배', ACC),
            ('온라인 가구 거래액', '물건 판매', None, None, 1.025, '+2.5%', GREY2), ('한샘', '전통 가구 강자', None, None, 0.782, '−21.8%', GREY2)]
    bx, bwmax = L + 2.0, 4.6
    for i, (nm, tag, a, b, mult, big, c) in enumerate(bars):
        y = 1.88 + i * 0.6
        text(s, L, y + 0.02, 1.9, 0.24, nm, 10.5, True, INK)
        text(s, L, y + 0.27, 1.9, 0.2, tag, 7.5, False, SUB)
        bw = bwmax * mult / 4.7
        box(s, bx, y + 0.08, bw, 0.34, c)
        if a: text(s, bx + 0.1, y + 0.08, bw - 0.2, 0.34, f'{a:,.1f}억 → {b:,.1f}억 원' + (' (2023→2025)' if nm == '아정당' else ''), 8, True, WHITE, anchor=MSO_ANCHOR.MIDDLE)
        text(s, bx + bw + 0.12, y + 0.02, 1.6, 0.46, big, 26 if i == 0 else 14, True, c if i else ACC, anchor=MSO_ANCHOR.MIDDLE)
    text(s, bx, 1.6, 4.0, 0.2, '막대 길이 = 기간 중 배수(아정당은 2023년 대비)', 7, False, MUTE)
    bar_msg(s, 4.38, '그런데 날짜가 바뀌었을 때, 다른 업체까지 다시 맞춰 주는 곳이 있을까요', DARK)


def s04_gap():
    # 2026-12-03 팀 피드백: 5장의 × 칸('다른 회사 업체와 일정 맞추기')을 같은 말로 이어 받음. 5장 = 업종 강자, 7장 = 연결 플랫폼·이사 서비스
    s = content('COMPETITION', '바뀐 날짜를 업체마다 다시 맞춰 주는 곳은 찾지 못했습니다',   # 12-03 논리 점검: '없다' → '찾지 못했다'
                '업체를 대신 예약해 주는 곳은 있습니다. 조사한 국내 서비스 중 다시 맞춰 준다고 밝힌 곳은 0곳입니다',   # 12-03 사용자 '미국 사례는 빼 줘도 될 듯': 해외는 노트·부록 출처에만
                '출처: 이사 일정 조율 경쟁사 상세(12-03, 국내 13곳 누리집·약관·보도), 전체 이야기 근거 점검(12-03, 숨고×호갱노노 등 국내 추가, 업체 자료·언론), 영구크린 2025(DART), 경쟁사 조사(11-25, 집닥). '
                '무브제 ‘체감 2~3배’는 자사 사이트 후기. × = 공개 자료에서 확인 안 됨. 해외 사례는 부록 출처. 당사 정리')
    nw, aw = 2.35, 2.75
    cw3 = W - nw - aw
    y0 = 1.62
    text(s, L + nw + 0.1, y0, aw - 0.1, 0.2, '어디까지 하나', 8, True, MUTE)
    text(s, L + nw + aw + 0.1, y0, cw3 - 0.1, 0.2, '바뀐 날짜를 다른 업체까지 다시 맞추기', 8, True, WARN)
    rows = [('사람 대행', '무브제(통인 계열)', '전담 디렉터가 전화로 인터넷 이전, 청소, 인테리어(제휴사) 시간을 맞춤', '△', '바뀔 때 절차는 공개 자료에 없음. 고가 주택 고객, 체감 2~3배(후기)'),
            ('이사 업체', '영구크린(매출 204.9억 원)', '자기 브랜드 안에서 이사, 청소, 에어컨, 인터넷 가입을 함께 판매', '×', '자기 브랜드 안에서만, 날짜 변경 절차는 공개 자료에 없음'),
            ('견적 비교', '숨고 · 짐싸(최대 9곳) · 다이사(3곳) · 당근', '업종마다 견적을 모아 업체와 연결하는 데까지', '×', '업종마다 따로, 날짜가 바뀌면 고객과 업체가 직접 다시 잡음(약관)'),
            ('인테리어 연결', '집닥', '시공 견적을 모아 시공 업체와 연결', '×', '시공 일정만, 이사·청소·배송 일정과는 따로(공개 자료 기준)'),
            ('이사·통신 연결', '아정당', '이사 업체 1곳 배정, 인터넷 가입은 부서가 따로', '×', '업체가 펑크 낼 때만 같은 업종 다른 업체로 교체')]
    # 12-03 미국 AI 대행 줄을 빼고 5줄로: 표 높이(1.82~3.89)는 그대로 두고 줄 높이를 늘림
    rh = (6 * (0.32 + 0.025)) / len(rows) - 0.025
    for i, (typ, who, a, mk, b) in enumerate(rows):
        y = 1.82 + i * (rh + 0.025)
        pad = (rh - 0.32) / 2
        box(s, L, y, nw + aw - 0.05, rh, LIGHT)
        text(s, L + 0.12, y + pad + 0.02, nw - 0.2, 0.16, typ, 9, True, INK)
        text(s, L + 0.12, y + pad + 0.17, nw - 0.15, 0.15, who, 6, False, SUB, spacing=1.0)
        text(s, L + nw + 0.1, y, aw - 0.2, rh, a, 7, False, SUB, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
        cx = L + nw + aw
        c = WARN if mk == '×' else SUB
        box(s, cx, y, cw3, rh, WHITE, line=c, lw=0.75)
        x_mark(s, cx + 0.08, y, rh, mk, c)
        text(s, cx + 0.4, y, cw3 - 0.46, rh, b, 7, True, c, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
    y = 1.82 + 6 * (0.32 + 0.025)
    cx = L + nw + aw
    box(s, L, y, nw + aw - 0.05, 0.3, ACC)
    text(s, L + 0.12, y, nw - 0.2, 0.3, 'ROOMOVE', 11, True, WHITE, anchor=MSO_ANCHOR.MIDDLE)
    text(s, L + nw + 0.1, y, aw - 0.2, 0.3, '이삿날 하나로 인테리어 시공부터 가구 배송까지 6곳', 7.5, True, WHITE, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
    box(s, cx, y, cw3, 0.3, ACC)
    box(s, cx + 0.08, y + 0.03, 0.24, 0.24, WHITE, MSO_SHAPE.OVAL)
    text(s, cx + 0.08, y + 0.03, 0.24, 0.24, '○', 10, True, ACC, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    text(s, cx + 0.4, y, cw3 - 0.46, 0.3, '하나가 밀리면 나머지 업체 일정이 자동으로 맞춰집니다', 7.5, True, WHITE, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
    job_strip(s, 4.22, '날짜가 바뀌면\n업체마다 다시 연락', ['다시 연락'] * 6, 'warn')
    text(s, L, 4.66, W, 0.22, '이렇게 여러 업체 날짜가 한꺼번에 몰리는 때가 이사입니다. 그래서 이사부터 합니다',
         10, True, ACC, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)


# ════════════════ 수미상관: 업계 강자의 '집 전체' 확장 (앞 시장 구간 ↔ 확장 구간 끝) ════════════════
# 근거: v2 덱 5장 MARKET·v3 초판(acd6197) 같은 장. 숫자 없는 연표라 최신 리서치와 다른 값 없음(오늘의집 무빙패스 '26.10 일치)
INCUMBENTS = [  # (회사, 원래 본업, 넓힌 순서)
    ('오늘의집', '인테리어 커머스', ["'19  시공 중개", "'22.1  이사 견적 연결", "'25.9  직영 부분 시공", "'26.10  이사 고객 멤버십"]),
    ('한샘', '가구·부엌 판매', ["'19~  리하우스 시공", "'25.9  A/S 본사 직영", "'26.6  상담~시공~AS 한 앱", "'26.7  홈닉 제휴"]),
    ('삼성물산 홈닉', '아파트 시공', ["'23.8  입주민 앱", "'24.12  타사 단지 도입", "'26.5  입주 전 서비스", "'26.8  입주 후 생활"]),
    ('LG전자', '가전 제조·판매', ["'23.7  가전 구독·관리", "'24.8  3D 홈뷰 평면도", "'24.12  외부 연결 개방"]),
    ('직방', '매물 정보', ["'18.4  시세 정보 인수", "'21.6  아파트 중개", "'22.7  스마트홈 기기 인수"]),
]
US_ROW = ('ROOMOVE', '이사 날짜 맞추기', ['지금  이사 날짜 맞추기(업체 6곳)', '①  에어컨 청소·필터·하자 보수', '②  2년 차 맞춤 추천 제휴', '③  다음 이사, 집 구하기는 중개사 제휴'])
INC_SRC = ('출처: 버킷플레이스·직방 감사보고서(DART), 삼성물산·LG전자 발표, 바이라인네트워크(2026.10)·지디넷(2026.7)·CEO스코어데일리(2025.9·2026.11)·쿠키뉴스(2026.6)·'
           '한국경제(2026.5·7)·머니투데이(2026.8)·토요경제(2026.11)·뉴데일리(2026.1)·아시아경제(2025.5). 회사 묶음은 당사 정리')


# 강자의 구멍(팀 피드백 2026-12-03 "그들의 구멍이 뭔지 확실히 보이지 않음" → 사용자 "시장에서 말해야"). 5장 주인공을 확장에서 구멍으로.
# 근거: 이사 일정 조율 경쟁사 상세(2026-12-03) 1절, 일정 조율 차별점(2026-12-03) 49·86행, 팀 피드백 대응 근거(2026-12-03) 1절 그룹 표,
#       확장 논리 근거(2026-12-03) 67행(직방). × = 공개 자료에서 확인 안 됨(안 한다고 증명한 것은 아님, 로그인 뒤 화면 미확인).
# 숨고 등 연결 플랫폼·이사 서비스는 7장으로 나눔(5장 = 업종 강자, 7장 = 연결 플랫폼·이사 서비스). 시장 좁히기 점검 결과 오면 다시 맞춤
HOLES = [  # (회사, 원래 본업, 넓혀 온 길(작게), 맡는 것, 다른 회사 업체와 일정 맞추기 근거)
    ('오늘의집', '인테리어 커머스', "시공 중개('19) → 이사 견적('22) → 직영 시공('25) → 멤버십('26)",
     '자기 쇼핑, 직영 부분 시공 일정,\n이사는 견적 5종 신청까지', '견적 2종 이상 신청 시 쿠폰만,\n업체 일정을 묶지 않음(보도자료)'),
    ('한샘', '가구·부엌 판매', "리하우스 시공('19~) → A/S 직영('25) → 한 앱('26) → 홈닉('26)",
     '자기 가구, 리하우스 시공, A/S', '이사·청소는 제휴 바우처,\n함께 맞추는 기능은 확인 안 됨'),
    ('삼성물산 홈닉', '아파트 시공', "입주민 앱('23) → 타사 단지('24) → 입주 전·후 서비스('26)",
     '도입한 단지 입주민의\n청소·시공·생활 서비스', '이사 업체와 연계 없음\n단지 밖 고객은 못 씀(언론)'),
    ('LG전자', '가전 제조·판매', "가전 구독·관리('23) → 3D 홈뷰('24) → 외부 연결 개방('24)",
     '자기 가전 구독·세척·이전설치', '가전 관리 일정만,\n이사·청소 일정은 확인 안 됨'),
    ('직방', '매물 정보', "시세 정보('18) → 아파트 중개('21) → 스마트홈('22)",
     '매물 정보와 계약까지', '이사 견적·일정 연계\n2025~2026 확인 안 됨'),
]
HOLE_SRC = '. × = 공개 자료에서 확인 안 됨(12-03 리서치)'


def x_mark(s, x, y, h, mark='×', color=WARN):
    """구멍 칸의 ×/△ 표시(빨간 테두리 원 안 글자)."""
    d = 0.24
    box(s, x, y + (h - d) / 2, d, d, WHITE, MSO_SHAPE.OVAL, line=color, lw=1.0)
    text(s, x, y + (h - d) / 2, d, d, mark, 10, True, color, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)


def inc_grid(s, rows, y0, rh, gap, dim=False, gaps=None):
    cw, cg, nx = (1.3, 0.04, L + 1.7) if gaps else (1.74, 0.05, L + 1.7)
    text(s, L, y0 - 0.24, 1.6, 0.2, '회사 · 원래 본업', 8, True, MUTE)
    text(s, nx, y0 - 0.24, 5.0, 0.2, '넓힌 영역 (시점순)', 8, True, MUTE)
    if gaps:
        gx = nx + 4 * (cw + cg) + 0.04; gw = R - gx
        text(s, gx, y0 - 0.24, gw, 0.2, '비어 있는 곳', 8, True, WARN)
    for i, (co, core, steps) in enumerate(rows):
        y = y0 + i * (rh + gap)
        us = co == 'ROOMOVE'
        box(s, L, y, 1.6, rh, ACC if us else (LIGHT if dim else DARK))
        tc = WHITE if us or not dim else SUB
        text(s, L + 0.12, y, 1.45, rh * 0.6, co, 9.5 if not dim else 8.5, True, tc, anchor=MSO_ANCHOR.BOTTOM)
        text(s, L + 0.12, y + rh * 0.58, 1.45, rh * 0.4, core, 7 if not dim else 6.5, False, LAV if us else (MUTE if dim else GREY1))
        for j, st in enumerate(steps):
            x = nx + j * (cw + cg); last = j == len(steps) - 1
            if us: fill, fc = (ACC if j == 0 else LAV), (WHITE if j == 0 else ACC)
            elif dim: fill, fc = LIGHT, MUTE
            else: fill, fc = (ACC if last else LIGHT), (WHITE if last else INK)
            box(s, x, y, cw, rh, fill)
            text(s, x + 0.08, y, cw - 0.12, rh, st, (7.5 if gaps else 8.5) if not dim else 7.5, True, fc, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
        if gaps and co in gaps:
            box(s, gx, y, gw, rh, WHITE, line=WARN, lw=0.75)
            text(s, gx + 0.08, y, gw - 0.14, rh, gaps[co], 7, True, WARN, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)


def s03b_incumbents():
    s = content('MARKET · 업계 강자', '강자들은 모두 넓히고 있지만, 다른 업체 일정은 맞추지 않습니다',
                '오늘의집, 한샘, 홈닉, LG전자, 직방 모두 자기 상품과 자기 시공, 자기 단지 안에서만 일정을 잡습니다',
                INC_SRC.replace('. 회사 묶음은 당사 정리', '') + HOLE_SRC)
    cw = [1.5, 2.55, 2.2, W - 1.5 - 2.55 - 2.2]
    xs = [L + sum(cw[:k]) for k in range(4)]
    y0, rh, gap = 1.86, 0.4, 0.045
    hdr = ['회사 · 원래 본업', '넓혀 온 길', '맡는 것', '다른 회사 업체와 일정 맞추기']
    for k, h in enumerate(hdr):
        text(s, xs[k] + (0.1 if k else 0), y0 - 0.25, cw[k] - 0.1, 0.2, h, 8, True, WARN if k == 3 else MUTE)
    for i, (co, core, path, own, hole) in enumerate(HOLES):
        y = y0 + i * (rh + gap)
        box(s, L, y, cw[0] - 0.05, rh, DARK)
        text(s, L + 0.12, y, cw[0] - 0.2, rh * 0.58, co, 9.5, True, WHITE, anchor=MSO_ANCHOR.BOTTOM)
        text(s, L + 0.12, y + rh * 0.56, cw[0] - 0.2, rh * 0.42, core, 7, False, GREY1)
        box(s, xs[1], y, cw[1] + cw[2] - 0.05, rh, LIGHT)
        text(s, xs[1] + 0.1, y, cw[1] - 0.15, rh, path, 6.5, False, MUTE, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
        text(s, xs[2] + 0.05, y, cw[2] - 0.15, rh, own, 7.5, True, INK, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
        box(s, xs[3], y, cw[3], rh, WHITE, line=WARN, lw=0.75)
        x_mark(s, xs[3] + 0.08, y, rh)
        text(s, xs[3] + 0.4, y, cw[3] - 0.46, rh, hole, 7, True, WARN, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
    bar_msg(s, 4.38, '강자들이 자기 업종 안에 머무는 사이, 업종을 넘어 업체를 찾아 주는 플랫폼이 컸습니다', DARK, WHITE, 10)


def s14b_bookend():
    s = content('EXPANSION · 같은 곳으로', '저희도 집 전체로 갑니다. 출발점이 이삿날일 뿐입니다',
                '다른 회사는 자기 상품에서 시작하고, ROOMOVE는 인테리어부터 설치까지 여섯 업체의 날짜에서 시작합니다',
                '회사별 확장 연표와 출처는 ' + pages('s03b_incumbents') + '장. ROOMOVE 줄은 ' + pages('s13_roadmap s20b_cycle') + '장(① 이후는 가설, 여는 조건은 당사 설계)')
    # 12-01 코멘트 대조 ④(사용자 2026-12-03): 5장과 같은 연표를 다시 그리지 않고, 다른 회사는 한 줄로 줄이고 ROOMOVE 줄만 크게
    nx = L + 1.7; cg = 0.05; cw = (R - nx - cg * 3) / 4
    text(s, L, 1.62, 1.6, 0.2, '회사 · 출발점', 8, True, MUTE)
    text(s, nx, 1.62, 5.0, 0.2, '넓혀 가는 길', 8, True, MUTE)
    y = 1.86; rh = 0.5
    box(s, L, y, 1.6, rh, LIGHT)
    text(s, L + 0.12, y, 1.45, rh * 0.6, '다른 회사', 9, True, SUB, anchor=MSO_ANCHOR.BOTTOM)
    text(s, L + 0.12, y + rh * 0.58, 1.45, rh * 0.4, '자기 상품', 7, False, MUTE)
    box(s, nx, y, R - nx, rh, LIGHT)
    text(s, nx + 0.12, y, R - nx - 0.24, rh, '오늘의집, 한샘, 홈닉, LG전자, 직방: 자기 상품에서 시작해 시공, 관리, 생활 서비스로 넓히지만 '
         '일정은 자기 상품 안에서만 잡습니다(' + pages('s03b_incumbents') + '장)', 8, False, SUB, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
    y = 2.5; rh = 0.78
    box(s, L, y, 1.6, rh, ACC)
    text(s, L + 0.12, y, 1.45, rh * 0.55, 'ROOMOVE', 12, True, WHITE, anchor=MSO_ANCHOR.BOTTOM)
    text(s, L + 0.12, y + rh * 0.55, 1.45, rh * 0.4, '이삿날 여섯 업체 날짜', 7.5, False, LAV)
    gates = ['수도권 한 권역 10~15가구', '이사 1건에 돈이 남으면', '관리 고객이 다시 찾으면, 2년 차부터', '2년 차에도 남아 있으면']
    for j, st in enumerate(US_ROW[2]):
        x = nx + j * (cw + cg); now = j == 0
        box(s, x, y, cw, rh, ACC if now else LAV)
        tag, body = st.split('  ', 1)
        text(s, x + 0.1, y + 0.08, cw - 0.16, 0.18, tag, 8, True, LAV if now else SUB)
        text(s, x + 0.1, y + 0.28, cw - 0.16, rh - 0.32, body, 9, True, WHITE if now else ACC, spacing=1.0)
        text(s, x + 0.02, y + rh + 0.06, cw - 0.04, 0.3, ('지금 · ' if now else '여는 조건 · ') + gates[j], 7, True, ACC if now else SUB, PP_ALIGN.CENTER, spacing=1.0)
    text(s, L, 3.78, W, 0.5, '다른 회사가 자기 상품을 중심에 두고 넓힐 때, ROOMOVE는 그 집의 날짜와 배치도를 중심에 두고 넓힙니다.\n'
         '그래서 강자의 상품도 저희 일정표에 올라갈 수 있습니다', 9, True, INK, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, spacing=1.1)
    bar_msg(s, 4.42, '자기 상품을 파는 게 아니라, 어느 회사 업체든 그 집 날짜에 맞춰 연결합니다. 그 길을 한 바퀴로 그리면 이렇습니다', DARK, WHITE, 9.5)


# ════════════════ 21. 주거 한 바퀴: 팀 덱 순환 도식(v2 10장 SPACE CYCLE) 위에 확장 단계 (사용자 2026-12-03) ════════════════
# 설문 숫자·출처는 v2 10장 그대로. 순환 선·사람 아이콘은 v2에서 배경 그림이라 도형으로 다시 그림. 단계·게이트는 18장 로드맵(ROADMAP·GATES·OPTION)과 같은 값
CYCLE = [  # (단계, 설문 문장, 10명 중, 비율)
    ('집 구하기', '“조건을 다 갖춘 집은 찾기 매우 어렵다”', '10명 중 9명', '87.6%가 동의'),
    ('이사·입주', '“이사 준비 과정이 복잡하고 어렵다”', '10명 중 8명', '80.9%가 동의'),
    ('짐이 늘 때', '지금 집의 불편한 점은 수납 부족', '10명 중 4명', '42.4%가 선택'),
    ('바꾸고 싶을 때', '“나만을 위한 공간을 만들고 싶다”', '10명 중 8명', '81.5%가 동의'),
]
CYCLE_NEXT = ('다음 이사', '“다른 집·지역으로 다시 이사할 것”', '10명 중 7명', '65.7%가 응답')
CYCLE_US = [  # 단계별 ROOMOVE (언제 여는지, 하는 일, 설명, 표시: now / next / later)
    ('③ · 다음 이사와 함께', '다음 집 매물 연결', '다음 집 매물은 중개사 제휴로 연결합니다(직접 중개 안 함). 보험·기기 연동은 숫자를 확인한 뒤, 빨라도 3년 차', 'later'),
    ('지금 · 수도권 10~15가구', '이사 날짜 맞추기', '인테리어 부분 시공, 청소, 이사, 인터넷, 에어컨, 가구 배송 날짜를 맞추고 새집에 가구를 미리 놓아 봅니다', 'now'),
    ('② · 관리 고객이 다시 찾으면, 2년 차부터', '가구·가전 맞춤 추천', '판매사 제휴(1년 차 0, 직매입·물류 없음). 새집 가구 자리에 맞는 제품을 고르고 배송 날짜를 잡습니다', 'next'),
    ('② · 커머스와 함께 엽니다', '인테리어, 리모델링 연결', '바꾸고 싶은 공간을 새집 배치도 위에서 정하고 시공 업체와 날짜를 연결합니다', 'next'),
]
CYCLE_CARE = ('① · 이사 1건에 돈이 남으면', '때 되면 챙기는 관리',
              '에어컨 청소, 필터 교체, 하자 보수 때를 알리고 그 업체를 다시 보냅니다')
CYCLE_NEXT_US = ('③ · 2년 차에도 남아 있으면', '만기 알림, 다음 이사', '계약 만기 3~6개월 전에 알리고 다음 이사 날짜를 다시 맞춥니다. 다음 집은 제휴 중개사가 찾습니다')
CYCLE_SRC = ('출처: 87.6%·80.9%·65.7% 엠브레인 이사 조사(2019.12) · 42.4% 한국주거학회 논문(2026) · 81.5% 엠브레인(2025). '
             '단계·조건은 당사 설계(지금 외에는 가설). 기기를 만들지 않는 근거: 직방 홈IoT 사업양수 현금 770억 원 뒤 하드웨어 매출 448 → 379억 원(DART)')


def s20b_cycle():
    s = content('EXPANSION · 주거 한 바퀴', '집 구할 때부터 다음 이사까지, 한 단계씩 맡습니다',
                '이사에서 시작해, 그 집의 다음 일까지 맡습니다. 각 단계는 앞 단계 숫자를 확인한 뒤 엽니다', CYCLE_SRC)
    xl, xr = 0.5, 9.5                          # 순환 선 왼쪽·오른쪽
    n = len(CYCLE); cx0 = 0.68; cw = (9.32 - cx0) / n; gap = 0.1
    ty, by = 1.74, 4.0                         # 위 선(단계 이름)·아래 선(다음 이사)
    lc, lw = ACC, 1.5
    line(s, xl, ty, xr, ty, lc, lw); line(s, xr, ty, xr, by, lc, lw)
    line(s, xr, by, xl, by, lc, lw); line(s, xl, by, xl, ty, lc, lw)
    def arrow(x, y, rot):
        a = box(s, x - 0.06, y - 0.06, 0.12, 0.12, lc, MSO_SHAPE.ISOSCELES_TRIANGLE); a.rotation = rot
    arrow(xr, 2.9, 180); arrow(xl, 2.9, 0); arrow(7.3, by, 270); arrow(2.7, by, 270)
    for i, (st, q, k, pct) in enumerate(CYCLE):
        x = cx0 + i * cw; pw = 1.41
        if i: arrow(x - 0.02, ty, 90)
        box(s, x + (cw - pw) / 2, ty - 0.15, pw, 0.3, INK, MSO_SHAPE.ROUNDED_RECTANGLE).adjustments[0] = 0.5
        text(s, x + (cw - pw) / 2, ty - 0.15, pw, 0.3, st, 10, True, WHITE, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
        text(s, x, 1.95, cw, 0.15, q, 6.5, False, SUB, PP_ALIGN.CENTER)
        text(s, x, 2.1, cw / 2 + 0.12, 0.2, k, 10, True, INK, PP_ALIGN.RIGHT, MSO_ANCHOR.MIDDLE)
        text(s, x + cw / 2 + 0.18, 2.1, cw / 2 - 0.2, 0.2, pct, 7, False, MUTE, anchor=MSO_ANCHOR.MIDDLE)
    # 단계별 ROOMOVE 카드
    cy, ch = 2.34, 0.8
    for i, (when, what, desc, kind) in enumerate(CYCLE_US):
        x = cx0 + i * cw + gap / 2; w = cw - gap
        if kind == 'now': fill, tc, wc, dc, ln = ACC, WHITE, LAV, LAV, None
        elif kind == 'next': fill, tc, wc, dc, ln = LAV, ACC, ACC, SUB, None
        else: fill, tc, wc, dc, ln = WHITE, MUTE, MUTE, MUTE, GREY1
        box(s, x, cy, w, ch, fill, line=ln, dash=ln is not None)
        text(s, x + 0.09, cy + 0.06, w - 0.18, 0.14, when, 6.5, True, wc)
        text(s, x + 0.09, cy + 0.21, w - 0.18, 0.2, what, 9.5, True, tc)
        text(s, x + 0.09, cy + 0.43, w - 0.18, 0.4, desc, 6.5, False, dc, spacing=1.0)
    # ① 관리: 입주 직후부터 사는 동안 내내(이사·입주 칸 가운데 ~ 바꾸고 싶을 때 칸 끝)
    x1 = cx0 + 1.5 * cw; x2 = cx0 + 4 * cw - gap / 2; y1, h1 = 3.2, 0.32
    box(s, x1, y1, x2 - x1, h1, LAV, line=ACC, lw=1)
    text(s, x1 + 0.1, y1, 1.45, h1, CYCLE_CARE[0], 6.5, True, ACC, anchor=MSO_ANCHOR.MIDDLE)
    text(s, x1 + 1.5, y1, 1.6, h1, CYCLE_CARE[1], 9, True, ACC, anchor=MSO_ANCHOR.MIDDLE)
    text(s, x1 + 3.1, y1, x2 - x1 - 3.18, h1, CYCLE_CARE[2], 6.5, False, SUB, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
    # 가운데 문장
    text(s, xl + 0.2, 3.56, xr - xl - 0.4, 0.22, '이사 때 만든 새집 배치도를 짐이 늘 때, 집을 바꾸고 싶을 때 그대로 다시 씁니다',
         10.5, True, INK, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    # 아래: 다음 이사
    st, q, k, pct = CYCLE_NEXT; pw = 1.41; px = 5.0 - pw / 2
    box(s, px, by - 0.15, pw, 0.3, INK, MSO_SHAPE.ROUNDED_RECTANGLE).adjustments[0] = 0.5
    text(s, px, by - 0.15, pw, 0.3, st, 10, True, WHITE, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    text(s, 0.68, 4.2, 2.3, 0.2, q, 7, False, SUB, PP_ALIGN.RIGHT, MSO_ANCHOR.MIDDLE)
    text(s, 3.05, 4.2, 0.9, 0.2, k, 10, True, INK, anchor=MSO_ANCHOR.MIDDLE)
    text(s, 3.95, 4.2, 0.8, 0.2, pct, 7, False, MUTE, anchor=MSO_ANCHOR.MIDDLE)
    when, what, desc = CYCLE_NEXT_US; x, w, y = 5.0 + 0.05, 9.32 - 5.05, 4.13
    box(s, x, y, w, 0.5, LAV)
    text(s, x + 0.1, y + 0.05, 1.7, 0.16, when, 6.5, True, ACC)
    text(s, x + 0.1, y + 0.22, 1.7, 0.22, what, 9.5, True, ACC)
    text(s, x + 1.85, y, w - 1.95, 0.5, desc, 6.5, False, SUB, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
    # 다음 이사 → 다시 집 구하기(왼쪽 선 위로)
    text(s, 0.68, 4.45, 4.1, 0.16, '다음 이사는 다시 집 구하기로 이어집니다', 6.5, True, ACC, PP_ALIGN.RIGHT)


# ════════════════ 24. CJ가 아직 없는 주거 시장 · 25. 쌓이는 주거 데이터 (팀 피드백 2026-12-03) ════════════════
# 근거: 리서치/팀 피드백 대응 근거 2026-12-03.md 1절(시장별 강자·CJ 계열 유무)·2절(그룹 활용 사례). 파일 확인 전 칸은 '근거 확인 중'
CJ_SRC_FILE = '팀 피드백 대응 근거(2026-12-03)'
CJ_MARKETS = [  # (집 안의 일, CJ 계열 지금, 이 시장의 강자, ROOMOVE가 여는 때) — 근거 1절 그룹별 비교
    ('이사 날짜 맞추기', '대한통운 이사 견적 메뉴(기업 이전 위주로 보임)', '무브제, 영구크린, 짐싸·다이사', '지금'),
    ('입주청소', '찾지 못함', '숨고, 미소, 롯데하이마트', '지금'),
    ('가전·가구 설치', '대한통운은 배송만, 설치는 확인 안 됨', '롯데하이마트, 가전사, 한샘', '지금'),
    ('가전 세척·수리·점검', '찾지 못함', 'LG전자 케어십, 롯데하이마트, 코웨이', '① 관리 연결'),
    ('렌탈·구독', '온스타일은 방송 판매만, 계정은 렌탈사', '코웨이, LG전자, 삼성전자', '① 렌탈 연결'),
    ('인테리어 시공', '온스타일 판매만(부분시공 매출 +148%), 시공은 협력사', '한샘 리하우스, 오늘의집, 집닥', '② 인테리어'),
]
CJ_SRC = ('출처: ' + CJ_SRC_FILE + ' 1절(CJ대한통운 누리집·사업보고서 2025, CJ뉴스룸 2026-07·08, 그룹별 비교는 공시·언론·업체 자료). '
          '‘찾지 못함’은 진출하지 않았다고 확정한 것은 아님. 여는 때는 로드맵 장(지금 외에는 가설)')


def s21a_cj_market():
    s = content('EXPANSION · CJ와의 관계', 'CJ 계열사가 아직 맡지 않은 집 안의 일입니다',
                'CJ는 집에 들어갈 물건을 팔고 나르지만, 이사 날짜 맞추기와 청소, 설치, 관리를 맡은 계열사는 찾지 못했습니다', CJ_SRC)
    cols = [('집 안의 일', 1.7), ('CJ 계열 지금', 3.2), ('이 시장의 강자', 2.8), ('ROOMOVE', 1.17)]
    x = L
    for c, cw in cols:
        text(s, x + 0.1, 1.6, cw - 0.1, 0.2, c, 8, True, ACC if c == 'ROOMOVE' else MUTE); x += cw
    rh = 0.36
    for i, row in enumerate(CJ_MARKETS):
        y = 1.84 + i * (rh + 0.04)
        box(s, L, y, W, rh, LIGHT)
        x = L
        for j, (t, (c, cw)) in enumerate(zip(row, cols)):
            pending = t == '근거 확인 중'
            fc = WARN if pending else (INK if j == 0 else ACC if j == 3 else (MUTE if t == '찾지 못함' else SUB))
            text(s, x + 0.1, y, cw - 0.15, rh, t, 9 if j == 0 else 8, j in (0, 3) or pending, fc, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0); x += cw
    bar_msg(s, 4.34, '이사 일정, 청소, 설치, 관리처럼 집 안에서 일어나는 일을 맡습니다. 커머스로 그룹 사업과 겹치지 않습니다\n이사 시점과 대형 품목 정보는 고객이 따로 동의한 경우에만 대한통운 배송일 맞춤에 씁니다', DARK, WHITE, 9, 0.46)


# 19. 다리 장(사용자 추가 2026-12-03 "이사에서 쌓인 데이터가 확장에 쓰이는 논리를 촘촘히"): 이사 때 모이는 정보 → 그 정보로 여는 다음 일 1:1
# 단계 이름은 24장 순환 도식·21장 로드맵과 같은 말(① 관리 연결 / ② 커머스 제휴 / ② 인테리어·리모델링 / ③ 다음 이사)
BRIDGE = [  # (이사 때 모이는 정보, 예, 그 정보로 여는 다음 일, 단계, 근거)
    ('우리 집 치수와 평면', '방 크기, 창과 콘센트 위치', '인테리어 견적을 다시 재지 않고 바로 받음, 짐이 늘 때 수납·가구 자리 제안', '② 인테리어·리모델링', 'KE: 매물 3D 스캔으로 설계·시공, 인테리어 순수입 154억 위안(언론)'),
    ('새집 가구 배치', '어디가 비었는지, 그 크기', '빈자리에 맞는 가구·가전 제안', '② 커머스 제휴', '—'),
    ('가전·설비 목록과 설치일', '에어컨, 보일러, 정수기, 인터넷', '에어컨 청소·필터 교체 때를 알려 드리고 이사 때 왔던 업체를 다시 연결', '① 관리 연결', 'HomeServe 유지율 82%, 고객당 약 1.9건(공시). 이사 때 끼워 판 계약은 1년 뒤 29%(Frontdoor)'),
    ('시공 기록', '부분 시공 날짜, 업체, 범위', '하자 접수와 보수 업체 연결', '① 관리 연결', '—'),
    ('이사 날짜와 계약 기간', '전세 2년 만기일(다른 회사도 아는 정보)', '만기 3~6개월 전 다음 이사 알림, 다음 집은 제휴 중개사가 찾음(직접 중개 안 함)', '③ 다음 이사', 'Porch: 이사 약 6주 전을 알아 보험 연결(공시)'),
    ('업체 일정 기록', '약속 날짜를 지켰는지, 바뀐 횟수', '다음 고객에게 믿을 만한 업체 추천, 업체 멤버십의 가치', '지금부터', '—'),
]
GROUP_USE = '이삿날·대형 품목 → 대한통운 배송일을 이삿날에 맞춤, 이사 전후 → 온스타일 리빙 제안(당사 추정, 제휴 전)'   # 근거 2절


def s12b_bridge():
    s = content('BRIDGE · 이사 때 모이는 정보', '이사 한 번에 그 집의 가구 배치, 설비, 시공 기록이 남습니다',
                '이사 날짜는 다른 회사도 압니다. 여러 회사 업체의 날짜와 약속을 지켰는지는 파는 상품이 없는 저희에게 남습니다',
                '출처: KE 2025 실적(언론), HomeServe 연차보고서 2019(1.9건 당사 계산), Frontdoor·Porch 10-K FY2025(근거 점검 12-03 C절). ‘—’ 칸은 국내 근거가 없어 MVP에서 확인(' + pages('a3_check') + '장). 그룹 활용은 ' + CJ_SRC_FILE + ' 2절(당사 추정). '
                '고객이 고른 업체에만 동의로, 계열사 제공은 별도 선택 동의로만(개인정보 보호법, 2018도13694)')
    cols = [('이사 때 남는 기록', 1.9), ('', 0.22), ('그 정보로 이어서 할 수 있는 서비스', 3.05), ('단계', 1.3), ('해외 근거 · 확인', 2.4)]
    x = L
    for c, cw in cols:
        if c: text(s, x + 0.08, 1.56, cw - 0.1, 0.2, c, 8, True, ACC if c.startswith('그 정보') else MUTE)
        x += cw
    rh, gp = 0.36, 0.035
    for i, (k, ex, nxt, stage, ev) in enumerate(BRIDGE):
        y = 1.78 + i * (rh + gp)
        x = L
        box(s, x, y, cols[0][1], rh, DARK)
        text(s, x + 0.08, y + 0.03, cols[0][1] - 0.12, 0.17, k, 8, True, WHITE)
        text(s, x + 0.08, y + 0.19, cols[0][1] - 0.12, 0.15, ex, 6.2, False, GREY1)
        x += cols[0][1]
        box(s, x + 0.03, y + rh / 2 - 0.08, 0.16, 0.16, ACC, MSO_SHAPE.RIGHT_ARROW)
        x += cols[1][1]
        box(s, x, y, cols[2][1] + cols[3][1], rh, LAV)
        text(s, x + 0.08, y, cols[2][1] - 0.12, rh, nxt, 7.3, True, ACC, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
        x += cols[2][1]
        box(s, x + 0.04, y + 0.07, cols[3][1] - 0.1, rh - 0.14, ACC if stage.startswith('①') else WHITE, MSO_SHAPE.ROUNDED_RECTANGLE)
        text(s, x + 0.04, y + 0.07, cols[3][1] - 0.1, rh - 0.14, stage, 6.8, True, WHITE if stage.startswith('①') else ACC, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
        x += cols[3][1]
        box(s, x + 0.04, y, cols[4][1] - 0.04, rh, LIGHT)
        dash = ev == '—'   # 2026-12-03 12-01 코멘트 대조 ⑤: 'MVP에서 확인' 세 칸 → '—', 각주 한 곳에만
        text(s, x + 0.12, y, cols[4][1] - 0.18, rh, ev, 9 if dash else 6.5, False, MUTE if dash else SUB, PP_ALIGN.CENTER if dash else PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE, spacing=1.0)
    gy = 1.78 + len(BRIDGE) * (rh + gp) + 0.02
    box(s, L, gy, W, 0.32, None, line=ACC, lw=1)
    text(s, L + 0.12, gy, 2.6, 0.32, '그룹 활용 · 따로 받는 선택 동의로만', 7.5, True, ACC, anchor=MSO_ANCHOR.MIDDLE)
    text(s, L + 2.75, gy, W - 2.87, 0.32, GROUP_USE, 7.2, True, WARN if GROUP_USE == '근거 확인 중' else INK, anchor=MSO_ANCHOR.MIDDLE)
    bar_msg(s, gy + 0.38, '이 기록으로 입주 뒤 할 일을 다시 묻지 않고 챙깁니다. 고객 정보는 팔지 않고, 고객이 고른 업체에만 동의를 받아 넘깁니다', DARK, WHITE, 9, 0.32)


# ════════════════════════ 31. 가설과 확인 방법 (팀 피드백 2026-12-03: "~이유로 ~가설을 정했고 ~를 하겠다") ════════════════════════
HYPOTHESES = [  # (번호, 이유, 가설, 확인 방법, 통과 기준, 지금 상태)
    ('01', '이사 준비가 복잡하다는 답이 80.9%(2019)이고, 바뀐 날짜를 다시 맞춰 준다고 밝힌 곳을 조사한 국내 서비스 중 찾지 못해서',
     '이사하는 가족은 업체 날짜 맞추기를 맡기고 싶어 한다',
     '심사 전 이사 가구 10명 면담(따로 연락한 업체 수, 일정이 밀려 다시 연락한 횟수, 결정을 미룬 비율), 입주 예정자 설문, MVP 신청률', '첫 측정 뒤 정함', '면담 전'),
    ('02', '업체 일이 끝난 뒤 수수료를 받고, 숨고는 업체 연결만으로 이익률 25.3%를 내서',
     '이사 1건에서 처리비와 고객 확보비를 빼고도 돈이 남는다',
     'MVP 1건 공헌이익, 일정 변경 1건 처리 시간(첫 5건 → 다음 10건), 흑자 조건인 제휴로 오는 비중, 업체 수수료 수용률, 1건 고객 확보비', '공헌이익 0보다 큼\n처리 시간 감소', '+3.7만 원\n추정'),
    ('03', '설비를 아는 HomeServe는 고객 82%가 해마다 갱신하고, 세입자는 평균 3.7년을 한 집에 살아서',
     '입주 뒤 에어컨 청소, 필터 교체, 하자 보수로 다시 찾는다',
     'MVP 가구 6개월 안 재문의, 12개월 안 재구매, 관리 업체 멤버십 지불 의향 면담', '첫 측정 뒤 정함', '가설'),
]


def s18a_hypotheses():
    s = content('HYPOTHESES', '세 가지 가설을 세웠고, 다음 6개월 MVP로 확인하겠습니다',
                '이유가 있어 세운 가설이고, 무엇으로 확인할지와 통과 기준을 미리 정했습니다',
                '출처: 80.9% 엠브레인 이사 인식 조사(2019.12), 재조율 0곳 이사 일정 조율 경쟁사 상세·전체 이야기 근거 점검(12-03, 국내), 숨고 25.3% 브레이브모바일 2025(DART), 82% HomeServe Annual Report 2019, 3.7년 「2025년도 주거실태조사」. +3.7만 원은 BM v5 추정. '
                '통과 기준이 없는 칸은 근거가 없어 첫 측정 뒤 정한다(당사 계획)')
    cols = [('이유', 2.4), ('가설', 1.95), ('확인 방법', 2.2), ('통과 기준', 1.07), ('지금', 0.8)]
    x = L + 0.45
    for c, cw in cols:
        text(s, x + 0.08, 1.58, cw - 0.1, 0.2, c, 8, True, ACC if c == '가설' else MUTE); x += cw
    rh = 0.8
    for i, row in enumerate(HYPOTHESES):
        y = 1.82 + i * (rh + 0.06)
        box(s, L, y, W, rh, LIGHT)
        circle_no(s, L + 0.08, y + (rh - 0.3) / 2, row[0], 0.3, 8.5)
        x = L + 0.45
        for j, (t, (c, cw)) in enumerate(zip(row[1:], cols)):
            if j == 1: box(s, x, y, cw, rh, LAV)
            fc = ACC if j == 1 else (WARN if j == 4 else SUB if j != 3 else INK)
            text(s, x + 0.08, y, cw - 0.14, rh, t, 9 if j == 1 else (6.8 if j == 2 else 7.5), j in (1, 3), fc, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0); x += cw
    bar_msg(s, 4.48, '세 가설 중 하나라도 틀리면, 무엇을 바꿀지 다음 장의 세 숫자로 판단합니다', DARK, WHITE, 10, 0.34)


# ════════════════════════ 7~9. 왜 이사부터 (근거: 리서치/왜 이사부터 논리·보강 2026-12-03) ════════════════════════
ENTRY_COLS = ['급한가\n(날짜 고정)', '여러 업종\n정보가 모이나', '강자가\n비어 있나', '우리가\n바로 할 수 있나', '빨리\n증명되나', '그 자체로\n돈이 되나']
ENTRIES = [  # (입구, 이삿날과 묶이는 방식, 기준 6개 ○△×) — 왜 이사부터 논리 2-2절 비교표 요약
    ('이사 (날짜 맞추기)', '다른 일의 날짜가 모두 이삿날 기준', ['○', '○', '△ 재조율만 빔', '△ 허가 업체 제휴', '○ 1~3개월', '×']),
    ('매물 찾기 (중개)', '집을 계약하면 이삿날이 정해짐', ['△', '△', '× 직방·다방', '× 공인중개사법', '×', '○']),
    ('전월세 계약·금융', '대출이 늦으면 이삿날이 밀린다', ['○', '○', '× 은행·HUG', '× 금융 규제', '×', '○']),
    ('인테리어', '입주 전에 끝나야 한다', ['△', '△', '× 오늘의집·집닥', '△ 등록 업종', '×', '○']),
    ('입주청소·홈서비스', '짐 들어오기 전', ['○', '×', '× 숨고·미소', '○', '○', '△']),
    ('가구·가전', '이사 뒤 배송·설치', ['△', '×', '× 오늘의집·하이마트', '△', '△', '○']),
    ('관리비·관리 앱', '퇴거일 기준으로 정산한다', ['×', '△', '× 아파트아이', '△ 단지 계약', '×', '△']),
    ('신축 입주', '이사의 한 갈래, 첫 시범 권역 후보', ['○', '○', '△ 홈닉·건설사 앱', '△ 건설사 계약', '△', '△']),
]


# WHY MOVING 01(팀 피드백 2026-12-03): 생애주기마다 공간 변화가 오고, 그 변화가 한꺼번에 모이는 때가 이사. 이사와 그 밖의 변화를 나눠 보여 줌
SPACE_CHANGES = [  # (때, 바뀌는 것, 그때 하는 일, 숫자, 숫자 설명)
    ('아이가 생길 때', '방 하나를 아이 방으로', '가구 몇 개를 사고 옮김', '', ''),
    ('짐이 늘 때', '수납이 모자람', '수납장 하나, 정리 업체 한 번', '42.4%', '지금 집의 불편한 점 ‘수납 부족’'),
    ('바꾸고 싶을 때', '나만의 공간을 원함', '도배나 부분 시공 하나', '81.5%', '“나만을 위한 공간을 만들고 싶다”'),
    ('집이 낡을 때', '설비가 고장 남', '수리 기사 한 번', '', ''),
]
MOVE_JOBS = ['인테리어 시공', '입주청소', '이사', '인터넷 설치', '에어컨 설치', '가구·가전 배송·설치']


def s05a_space_change():
    s = content('BRIDGE · 이사에서 쌓는 역량', '이사 때 만든 배치도와 날짜 맞추기를, 살면서 다시 씁니다',
                '이사 때는 업체 여섯 곳의 날짜가 이삿날에 몰리고, 살면서는 한두 가지씩 옵니다',
                '출처: 42.4% 한국주거학회 논문 설문(2026, 중복응답), 81.5% 엠브레인 홈인테리어 인식 조사(2025, 1,000명), 80.9% 엠브레인 이사 인식 조사(2019.12, 이사 경험자 1,000명). '
                '‘그때 하는 일’과 이사 때 맡길 일 6가지는 예시 가족 기준(당사 정리)')
    lw = 4.75
    text(s, L, 1.58, lw, 0.2, '살면서 집을 고치고 바꿀 때: 같은 배치도를 다시 씀', 9.5, True, SUB)
    rh, gp = 0.56, 0.06
    for i, (when, what, do, big, d) in enumerate(SPACE_CHANGES):
        y = 1.84 + i * (rh + gp)
        box(s, L, y, lw, rh, LIGHT)
        text(s, L + 0.12, y + 0.06, 1.3, 0.22, when, 9.5, True, INK)
        text(s, L + 0.12, y + 0.3, 1.3, 0.2, what, 7, False, SUB)
        text(s, L + 1.45, y, 1.75, rh, do, 8, False, INK, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
        if big:
            text(s, L + 3.2, y + 0.04, lw - 3.3, 0.26, big, 13, True, INK, PP_ALIGN.RIGHT)
            text(s, L + 3.0, y + 0.31, lw - 3.1, 0.22, d, 6, False, SUB, PP_ALIGN.RIGHT)
    # 이사에서 살면서로 이어지는 화살표(이사 → 살면서)
    box(s, L + lw + 0.08, 2.72, 0.32, 0.42, ACC, MSO_SHAPE.LEFT_ARROW)
    # 오른쪽: 이사
    rx = L + lw + 0.5; rw = R - rx
    box(s, rx, 1.58, rw, 2.66, ACC)
    text(s, rx + 0.18, 1.68, rw - 0.36, 0.2, '이사할 때: 이삿날 하루에 몰림', 9.5, True, LAV)
    text(s, rx + 0.18, 1.92, rw - 0.36, 0.42, '새집 가구 자리 + 업체 여섯 곳', 15, True, WHITE)
    jw = (rw - 0.36 - 0.08) / 2
    for k, j in enumerate(MOVE_JOBS):
        x = rx + 0.18 + (k % 2) * (jw + 0.08); y = 2.42 + (k // 2) * 0.32
        box(s, x, y, jw, 0.27, WHITE, MSO_SHAPE.ROUNDED_RECTANGLE)
        text(s, x, y, jw, 0.27, j, 8, True, ACC, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    text(s, rx + 0.18, 3.42, rw - 0.36, 0.3, '80.9%', 18, True, WHITE)
    text(s, rx + 1.2, 3.44, rw - 1.38, 0.36, '“이사 준비 과정이 복잡하고 어렵다”\n(이사 경험자, 2019)', 7, False, LAV, spacing=1.0)
    text(s, rx + 0.18, 3.86, rw - 0.36, 0.3, '여기서 새집 배치도와 날짜 맞추기를 먼저 만듭니다', 8, True, WHITE)
    bar_msg(s, 4.42, '이렇게 이사 한 번을 맡으면, 그 집에 대한 기록이 남습니다', DARK, WHITE, 10.5, 0.36)


def s05_why_entry():
    s = content('부록 · 왜 이사부터', '이삿날이 정해지면 다른 업체 날짜도 따라 정해집니다',
                '이삿날이 정해지면 대출, 인테리어, 청소, 인터넷 설치, 배송 날짜가 따라 정해집니다',
                '출처: 왜 이사부터 논리(12-03) 2절(당사 판단). 공인중개사법 제18조의2, 금융 중개 규제, 이사 건당 중개수수료 금지는 개정 화물법(2027-09-23 시행). '
                '‘그 자체로 돈’ ×: Updater 2017년 이사 236만 건·연매출 약 237만 달러(ASX 공시). 검증 기간 1~3개월은 업체 예약 안내 기준(왜 이사부터 보강 2026-12-03)')
    nw = 2.05; cw = (W - nw) / len(ENTRY_COLS)
    for j, c in enumerate(ENTRY_COLS):
        text(s, L + nw + j * cw, 1.56, cw, 0.3, c, 7, True, MUTE, PP_ALIGN.CENTER, spacing=0.95)
    rh = 0.285
    for i, (nm, tie, v) in enumerate(ENTRIES):
        y = 1.9 + i * (rh + 0.025)
        me = i == 0
        box(s, L, y, W, rh, LAV if me else LIGHT)
        text(s, L + 0.1, y + 0.015, nw - 0.12, 0.15, nm, 8.5, True, ACC if me else INK)
        text(s, L + 0.1, y + 0.16, nw - 0.12, 0.12, tie, 6, False, ACC if me else SUB)
        for j, t in enumerate(v):
            c = INK if t.startswith('○') else (SUB if t.startswith('△') else MUTE)
            if me: c = WARN if t.startswith('×') else ACC
            text(s, L + nw + j * cw, y, cw, rh, t, 11 if len(t) == 1 else 7, True, c, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    bar_msg(s, 4.43, '다른 시작점은 이미 강자가 있거나 법으로 막혀 있습니다. 이사로 고객을 만나고, 매출은 입주 뒤 관리에서 냅니다', DARK, WHITE, 10, 0.36)


def s05b_why_often():
    s = content('PROBLEM · 첫 고객', '그래서 업체 날짜가 이삿날 하루에 몰리는 이사부터 합니다',   # 12-03 논리 점검: '가장 많은' 대신 / 기준 4절: '묶인다' 금지 → '몰린다'
                '한 해 611.8만 명이 이사합니다. 결혼(24만 건), 출산(25만 명)보다 20배 넘게 잦습니다',
                '출처: 주거실태조사 2025·국내인구이동통계·혼인·출생 통계 2025(언론 인용, 근거 점검 12-03 B절, 사람·건 단위가 달라 배수는 대략값), 당근 보도자료(2024-10-24), '
                'Verplanken & Roy 2016, Epsilon 2012(재인용). 첫 시장: 350만 = 일반가구 2,249.5만 × 2년 안 이사 31.2% ÷ 2(당사 추정), 35만은 그 10%(가정), 3,510건은 35.1만의 1%(BM v5)')
    n0 = len(s.shapes)   # 아래 본문은 페르소나 줄 높이만큼 내린다
    # ① 2년 안 이사
    lw = 3.0
    text(s, L, 1.62, lw, 0.2, '최근 2년 안에 이사 온 가구', 9.5, True, SUB)
    bars = [('월세', 58.2, ACC), ('전세', 49.9, ACC), ('전체', 31.2, GREY2), ('자가', 16.2, GREY2)]
    for i, (nm, v, c) in enumerate(bars):
        y = 1.86 + i * 0.3
        text(s, L, y, 0.45, 0.3, nm, 9.5, True, INK, anchor=MSO_ANCHOR.MIDDLE)
        bw = 1.85 * v / 58.2
        box(s, L + 0.5, y + 0.05, bw, 0.2, c)
        text(s, L + 0.56 + bw, y, 0.7, 0.3, f'{v}%', 10.5, True, c if c == ACC else SUB, anchor=MSO_ANCHOR.MIDDLE)
    # 첫 시장 크기(12-01 코멘트 대조 ①, 사용자 2026-12-03): 4장 28조 원 → 첫 고객 가구 수 → 3년 차 SOM. 금액 없이 가구 수만
    text(s, L, 3.1, lw, 0.18, '28조 원을 쓰는 가구 중 첫 시장', 8, True, SUB)
    fw, fa = 0.86, 0.21
    for k, (big, d) in enumerate([('약 350만 세대', '한 해 이사(당사 추정)'), ('약 35만 가구', '첫 고객 조건(가정)'), ('3,510건', '3년 차 목표')]):
        x = L + k * (fw + fa); last = k == 2
        box(s, x, 3.3, fw, 0.44, ACC if last else LAV)
        text(s, x, 3.33, fw, 0.2, big, 8.5, True, WHITE if last else ACC, PP_ALIGN.CENTER)
        text(s, x, 3.53, fw, 0.18, d, 6, False, LAV if last else SUB, PP_ALIGN.CENTER)
        if k < 2: box(s, x + fw + 0.04, 3.44, fa - 0.08, 0.16, ACC, MSO_SHAPE.RIGHT_ARROW)
    text(s, L, 3.8, lw, 0.2, '반대 근거: 이동자는 1974년 이후 가장 적음(고령화, 신축 감소)', 6.3, False, SUB)
    # ② 먼저 검색
    x2, w2 = 3.72, 2.55
    box(s, x2, 1.62, w2, 2.42, DARK)
    text(s, x2 + 0.16, 1.72, w2 - 0.3, 0.2, '이사철, 고객이 먼저 검색한다', 8.5, True, GREY1)
    text(s, x2 + 0.16, 1.96, w2 - 0.3, 0.42, '약 2배', 22, True, WHITE)
    text(s, x2 + 0.16, 2.4, w2 - 0.3, 0.2, '당근 ‘이사’ 검색량(가을 이사철 한 달)', 7, False, GREY1)
    text(s, x2 + 0.16, 2.74, w2 - 0.3, 0.42, '+73%', 22, True, WHITE)
    text(s, x2 + 0.16, 3.18, w2 - 0.3, 0.36, '용달, 청소, 수리, 시공 같은\n이사 관련 업체 이용 전환(전년 대비)', 7, False, GREY1, spacing=1.0)
    text(s, x2 + 0.16, 3.62, w2 - 0.3, 0.36, '이사철에는 광고 없이도\n고객이 먼저 검색', 8, True, LAV, spacing=1.0)
    # ③ 다시 고른다
    x3 = x2 + w2 + 0.12; w3 = R - x3
    box(s, x3, 1.62, w3, 2.42, LIGHT)
    text(s, x3 + 0.16, 1.72, w3 - 0.3, 0.2, '이사할 때 쓰던 업체를 다시 고름', 8.5, True, SUB)
    text(s, x3 + 0.16, 1.96, w3 - 0.3, 0.42, '3개월', 22, True, INK)
    text(s, x3 + 0.16, 2.4, w3 - 0.3, 0.3, '이사 직후 새 제안이 먹히는 기간\n(영국 현장실험 800명, 논문)', 7, False, SUB, spacing=1.0)
    text(s, x3 + 0.16, 2.74, w3 - 0.3, 0.42, '27~30%', 22, True, INK)
    text(s, x3 + 0.16, 3.18, w3 - 0.3, 0.36, '미국 이사자 중 인터넷·TV 사업자를 바꾼\n비율(2012 설문, 나머지 70%는 유지)', 7, False, SUB, spacing=1.0)
    text(s, x3 + 0.16, 3.62, w3 - 0.3, 0.36, '국내 인터넷도 이사하면\n이전이나 새로 신청 필요', 8, True, ACC, spacing=1.0)
    for sh in list(s.shapes)[n0:]:
        sh.top = sh.top + Inches(0.3)
    box(s, L, 1.56, W, 0.3, DARK)
    text(s, L + 0.14, 1.56, 0.8, 0.3, PERSONA[0], 10, True, WHITE, anchor=MSO_ANCHOR.MIDDLE)
    text(s, L + 0.85, 1.56, W - 1.0, 0.3, '38세 맞벌이, 초등 1학년 아이, 수도권 아파트 전세. 2년 만기마다 이사를 고민합니다', 8, False, GREY1, anchor=MSO_ANCHOR.MIDDLE)
    bar_msg(s, 4.43, '2년마다 이사하는 지현네는 그때마다 업체 여섯 곳의 날짜를 혼자 맞춥니다', ACC, WHITE, 10, 0.36)


# ════════════════════════ 7. PROBLEM ════════════════════════
def s07_problem():
    s = content('PROBLEM', '지현네는 업체 여섯 곳의 날짜를 혼자 맞춥니다',
                '이삿날은 쉽게 못 바꾸는데, 하나가 밀리면 업체마다 다시 연락해야 하고 당일에는 추가 비용까지 나옵니다',
                '출처: 엠브레인 이사 조사(2019-12, 1,000명), 소비자원 자료 인용 보도(SBS Biz 2026-10-07, 경향신문 2026-06-16, 헤럴드경제 2026-04-20), 서울시 누리집(2023~2025), '
                '02 인용은 맘카페 공개 글(소비자 언어 2026-12-03). 왼쪽 아래 말과 ‘여섯 곳’은 예시 가족 기준')
    # 왼쪽: 가족 한 명에게 몰리는 선
    cx, cy = 2.05, 2.84
    vendors = ['인테리어', '입주청소', '이사', '인터넷', '에어컨', '가구·가전']   # 덱 전체 같은 6가지, 일정 순서
    import math
    for i, v in enumerate(vendors):
        a = math.radians(-90 + i * 60)
        vx, vy = cx + 1.0 * math.cos(a), cy + 0.95 * math.sin(a)
        line(s, cx, cy, vx, vy, GREY1, 1)
        box(s, vx - 0.45, vy - 0.15, 0.9, 0.3, LIGHT, MSO_SHAPE.ROUNDED_RECTANGLE)
        text(s, vx - 0.45, vy - 0.15, 0.9, 0.3, v, 8, True, INK, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    box(s, cx - 0.42, cy - 0.27, 0.84, 0.54, DARK, MSO_SHAPE.OVAL)
    text(s, cx - 0.42, cy - 0.27, 0.84, 0.54, '가족', 11, True, WHITE, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    # 살릴 옛 멘트(12-01 코멘트 ⓜ1, 사용자 2026-12-03): 지현네(예시 가족) 말로 두고, 맘카페 실제 인용(오른쪽)과 섞지 않음
    text(s, L, 4.02, 2.95, 0.36, '“맡길 업체는 넘치는데,\n날짜를 같이 맞춰 줄 곳이 없네요”(지현네)', 8, True, ACC, PP_ALIGN.CENTER, spacing=1.0)
    probs = [('01', '“업체마다 따로 전화해서 날짜를 내가 맞춰요”', '80.9%', '이사 준비가 복잡하고 어렵다(2019)'),
             ('02', '“하나 맞추면 하나가 틀어지는 느낌”(이사 준비 카페 글)', '25.2% · 26.4%', '인테리어 피해 중 공사 기간 미준수 등 · 가구 배송 피해 중 지연·미배송'),
             ('03', '“당일에 가서야 추가 비용이 있다고 해요”', '603 → 961건', '이사 피해구제 3년 연속 증가 · 소규모 이사 추가 비용 24.9%')]
    rx, rw = 3.65, R - 3.65
    for i, (n, q, big, d) in enumerate(probs):
        y = 1.64 + i * 0.88
        box(s, rx, y, rw, 0.8, LIGHT)
        circle_no(s, rx + 0.12, y + 0.12, n, 0.28, 8)
        text(s, rx + 0.5, y + 0.05, 3.3, 0.16, ['정보 모으기', '일정 맞추기', '당일 실행'][i], 7, True, ACC)
        text(s, rx + 0.5, y + 0.2, 3.3, 0.28, q, 9.5, True, INK, anchor=MSO_ANCHOR.MIDDLE)
        text(s, rx + 0.5, y + 0.48, 3.3, 0.3, d, 7, False, SUB, spacing=1.0)
        text(s, rx + 3.85, y, rw - 3.97, 0.8, big, 15, True, WARN if i else INK, PP_ALIGN.RIGHT, MSO_ANCHOR.MIDDLE)
    bar_msg(s, 4.4, '그래서 이삿날 하나만 받아, 나머지 업체 날짜를 저희가 맞춥니다', LAV, ACC, 10.5)


# ════════════════════════ 8~12. SOLUTION ════════════════════════
def s08_solution():
    s = content('SOLUTION', '이삿날만 넣으면 계획과 실행 일정이 순서대로 잡힙니다',   # 사용자가 창에서 직접 고침(2026-12-03)
               
                '하나가 밀리면 나머지는 자동으로 맞춰지고, 업체는 새집 배치도를 받고 옵니다',   # 12-03 밤 사용자 '솔루션은 그대로': 레드팀 전 부제로 되돌림
                '화면은 설명용 목업, 날짜·층수·인테리어 시공 기간(부분 시공 3일)은 예시 가족(수도권 아파트 전세 세입자 가족, 30대 부부·아이 1명) 기준. 1단계(MVP)에서는 업체 확정을 매니저가 전화로 받고 고객 화면은 같음. 스캔 인식은 MVP 구현 범위 확인 필요')
    # 입력 화면
    x, y, w, h = L, 1.6, 2.35, 2.75
    yy = phone(s, x, y, w, h, '① 입력', '이삿날만 넣어요', '집은 스캔해 새집 배치를 정해요')   # 레드팀 전 라벨로 되돌림
    for i, (k, v, c) in enumerate([('이삿날', '3월 14일', ACC), ('지금 집', '○○동 12층', INK), ('새집', '△△동 18층', INK), ('새집 배치', '시뮬레이션 완료', ACC)]):
        field(s, x + 0.12, yy + i * 0.25, w - 0.24, k, v, c, 0.21, 7.5)
    text(s, x + 0.12, yy + 1.02, w - 0.24, 0.45, '☑ 인테리어(도배·장판·줄눈 등)  ☑ 입주청소\n☑ 이사  ☑ 인터넷 설치  ☑ 에어컨 설치\n☑ 가구·가전 배송·설치', 6.5, False, INK, spacing=1.0)
    text(s, x + 0.12, yy + 1.5, w - 0.24, 0.18, '업체는 그 날짜에 되는 2~3곳만 추천해요', 6.5, True, ACC)   # 선택지 축소(기본값 2~3곳)
    btn(s, x + 0.12, y + h - 0.34, w - 0.24, '일정 짜기')
    # 화살표
    box(s, 3.05, 2.75, 0.5, 0.4, ACC, MSO_SHAPE.RIGHT_ARROW)
    # 일정표
    x2, w2 = 3.7, R - 3.7
    box(s, x2, 1.6, w2, 2.75, WHITE, MSO_SHAPE.ROUNDED_RECTANGLE, LINE)
    text(s, x2 + 0.16, 1.7, 3, 0.15, '② 일정표', 6.5, True, ACC)
    text(s, x2 + 0.16, 1.87, 4.5, 0.22, '순서대로 잡았어요 · 업체 6곳에 요청서를 보냈어요', 9.5, True, INK)
    rows = [('인테리어 시공', 10, 3, DARK), ('입주청소', 13, 1, DARK), ('이사(오전)', 14, 0.5, DARK), ('인터넷 설치(오후)', 14.5, 0.5, DARK),
            ('에어컨 설치(오후)', 14.5, 0.5, DARK), ('가구·가전 배송·설치', 15, 1, DARK)]
    gantt(s, x2 + 0.16, 2.16, w2 - 0.32, rows, lab_w=1.3, rh=0.25, size=8, axis=9)
    card(s, x2 + 0.16, 3.93, w2 - 0.32, '순서: 인테리어는 청소 전, 청소는 짐 들어오기 전, 인터넷·에어컨은 이사 당일 오후, 가구·가전은 다음 날', 0.3, 7.5)
    keys = [('날짜 하나', '이삿날만 입력'), ('자동으로 조율', '나머지 일정도 맞춰짐'), ('배치도 첨부', '업체 요청서에 자동으로')]
    for i, (k, d) in enumerate(keys):
        x = L + i * (W / 3)
        circle_no(s, x, 4.47, f'0{i + 1}', 0.28, 8)
        text(s, x + 0.36, 4.43, 1.3, 0.36, k, 10, True, INK, anchor=MSO_ANCHOR.MIDDLE)
        text(s, x + 1.45, 4.43, W / 3 - 1.5, 0.36, d, 7.5, False, SUB, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)


def s09_before_after():
    s = content('SOLUTION · BEFORE / AFTER', '같은 이사라도 ROOMOVE에서는 날짜 하나만 고치면 됩니다',
                '지금은 업체 여섯 곳에 다시 전화하고, ROOMOVE에서는 확인을 한 번 누릅니다',
                '예시 가족 시나리오(수도권 아파트 전세 세입자 가족, 맡길 일 6개: 인테리어 부분 시공·입주청소·이사·인터넷 설치·에어컨 설치·가구·가전 배송). 가족이 실제로 한 연락 수는 MVP에서 처음 잰다')
    scenes = [('6주 전', '인테리어·청소·이사·인터넷·에어컨·가구\n업체에 각각 전화, 날짜는 메모장에', '이삿날 입력, 새집 배치 시뮬레이션\n→ 일정표와 요청서가 한 번에'),
              ('2주 전', '이삿날 3일 밀림 → 여섯 곳에 다시 전화\n인테리어도 다시 잡고, 청소는 못 잡아 이사 뒤로', '날짜 하나 고침 → 인테리어부터 인터넷까지\n자동 조율, 청소는 대안 업체 → ‘확인’'),
              ('이사 당일', '“엘리베이터에 소파가 안 들어가요,\n사다리차 추가요”', '업체가 배치도대로 가구를 놓고\n사다리차도 견적에 이미 포함'),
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
    bar_msg(s, 4.42, '지금: 업체 여섯 곳에 다시 전화   →   ROOMOVE: 날짜 하나 고치고 확인', DARK)


def s10_aha():
    s = content('SOLUTION · DEMO', '이삿날이 사흘 밀려도 전화 여섯 통 대신 확인 한 번이면 됩니다',
                '인테리어부터 인터넷까지 나머지 일정이 자동으로 맞춰지고, 바뀐 업체에만 변경 요청이 갑니다',
                '데모 45초, 날짜·업체·크기는 예시. 1단계(MVP)에서는 업체 확정을 매니저가 전화로 받는다(고객 화면은 같음). 일정 지연 근거: 인테리어 피해 중 공사 기간 미준수 등 25.2%(SBS Biz 2026-10-07), '
                '온라인 가구 피해 중 배송 지연·미배송 26.4%(경향신문 2026-06-16), 모두 소비자원 자료 인용 보도')
    n, g = 5, 0.08
    w = (W - g * (n - 1)) / n; y, h = 1.58, 3.2
    xs = [L + i * (w + g) for i in range(n)]
    # ① 입력
    x = xs[0]; yy = phone(s, x, y, w, h, '① 입력 · 0~8초', '이삿날만', '새집 배치는 스캔으로')
    for i, (k, v) in enumerate([('이삿날', '3/14'), ('지금 집', '12층'), ('새집', '18층'), ('새집 배치', '완료')]):
        field(s, x + 0.08, yy + i * 0.24, w - 0.16, k, v, ACC if i < 2 else INK, 0.2, 7)
    text(s, x + 0.08, yy + 1.0, w - 0.16, 0.4, '☑ 인테리어 ☑ 입주청소\n☑ 이사 ☑ 인터넷\n☑ 에어컨 ☑ 가구·가전', 6.5, False, INK, spacing=1.0)
    btn(s, x + 0.08, y + h - 0.78, w - 0.16, '일정 짜기')
    caption(s, x, y + h - 0.47, w, '“넣는 건 이삿날 하나,\n집은 스캔 한 번입니다”')
    # ② 일정표
    x = xs[1]; yy = phone(s, x, y, w, h, '② 일정표 · 8~18초', '순서대로 잡았어요', '업체 6곳에 요청서 보냄')
    yy = gantt(s, x + 0.08, yy, w - 0.16, PLAN, lab_w=0.5, rh=0.22, size=6, axis=6.5, days=DAYS_DEMO)
    card(s, x + 0.08, yy + 0.08, w - 0.16, '요청서 6곳 보냄 · 확정 0/6')
    caption(s, x, y + h - 0.47, w, '“일정이 자동으로 맞춰지고,\n요청서가 한 번에 가요”')
    # ③ 아하
    x = xs[2]; yy = phone(s, x, y, w, h, '③ 이삿날 변경 · 전 세입자 사정', '이삿날이 3일 밀렸어요', '나머지 일정이 자동으로 맞춰졌어요', hi=True)
    yy = gantt(s, x + 0.08, yy, w - 0.16, MOVED, lab_w=0.5, rh=0.22, size=6, axis=6.5, days=DAYS_DEMO)
    card(s, x + 0.08, yy + 0.08, w - 0.16, '청소: 대안 업체 B · 3/16 오전 가능', 0.3)
    caption(s, x, y + h - 0.47, w, '“날짜 하나 고쳤는데,\n나머지가 자동으로 맞춰졌습니다”')
    # ④ 확인
    x = xs[3]; yy = phone(s, x, y, w, h, '④ 확인 · 30~38초', '확인 한 번이면 돼요', '바뀐 업체에만 요청')
    for i, (k, v) in enumerate([('인테리어', '10 → 13'), ('입주청소', '업체 B · 16'), ('이사', '14 → 17'), ('인터넷·에어컨', '14 → 17'), ('가구·가전', '15 → 18')]):
        field(s, x + 0.08, yy + i * 0.23, w - 0.16, k, v, ACC, 0.2, 6.5)
    card(s, x + 0.08, yy + 1.2, w - 0.16, '변경 요청 5곳 · 대안 1곳\n추가 비용 없음(예시)', 0.36)
    btn(s, x + 0.08, y + h - 0.78, w - 0.16, '확인')
    caption(s, x, y + h - 0.47, w, '“가족이 하는 건\n확인 한 번입니다”')
    # ⑤ 업체 알림
    x = xs[4]; yy = phone(s, x, y, w, h, '⑤ 업체 알림 · 38~45초', '업체는 배치도도 받아요', '이사 업체가 받는 메시지')
    box(s, x + 0.08, yy, w - 0.16, 1.12, LIGHT, MSO_SHAPE.ROUNDED_RECTANGLE)
    text(s, x + 0.14, yy + 0.06, w - 0.28, 1.04, '[ROOMOVE] 일정 변경 요청\n이사 3/14 → 3/17 오전\n배치도 첨부(소파·침대 자리)\n소파 2,400mm → 사다리차 필요\n사다리차 견적에 포함',
         6.5, False, INK, spacing=1.05)
    btn(s, x + 0.08, yy + 1.2, w - 0.16, '수락')
    card(s, x + 0.08, yy + 1.5, w - 0.16, '고객 화면: 확정 6/6')
    caption(s, x, y + h - 0.47, w, '“바뀐 날짜와 배치도를\n같이 받습니다”')


def paste_plan(sl, x, y, k):
    """v2 덱 20장 'AI 공간 솔루션' 평면도 도식(스캔 목업)을 비율 k로 줄여 (x, y)에 붙인다."""
    ox, oy = Inches(0.56), Inches(1.86)
    for el in PLAN_SHAPES:
        e = copy.deepcopy(el)
        xf = e.find('.//' + qn('a:xfrm'))
        off, ext = xf.find(qn('a:off')), xf.find(qn('a:ext'))
        off.set('x', str(int(Inches(x) + (int(off.get('x')) - ox) * k))); off.set('y', str(int(Inches(y) + (int(off.get('y')) - oy) * k)))
        ext.set('cx', str(int(int(ext.get('cx')) * k))); ext.set('cy', str(int(int(ext.get('cy')) * k)))
        for sz in e.iter(qn('a:rPr')):
            if sz.get('sz'): sz.set('sz', str(max(600, int(int(sz.get('sz')) * k))))
        sl.shapes._spTree.append(e)


def s11_house():
    s = content('SOLUTION · 새집 배치', '새집에 미리 놓아 본 그대로, 이삿날 옮겨 드립니다',
                '두 집을 스캔해 새집 가구 배치를 미리 정하면, 그 배치도가 인테리어·이사 업체의 일정과 작업 지시로 이어집니다',
                '배치 화면은 시연 화면(스캔·배치 시뮬레이션의 MVP 구현 범위는 확인 필요). 작업 지시는 예시. '
                '추가 비용 근거: 서울시 누리집(이사 피해구제 2023~2025), 소비자원 자료 인용 보도(소규모 이사 추가 비용 24.9%, 헤럴드경제 2026-04-20·YTN, 청소 20.5%)')
    # 흐름 띠
    steps = ['① 두 집 스캔', '② 새집 배치 시뮬레이션', '③ 업체 일정·작업 지시 자동 연결', '④ 이삿날 배치도대로 설치']
    sw = W / len(steps)
    for i, t in enumerate(steps):
        box(s, L + i * sw, 1.56, sw + 0.05, 0.28, ACC if i == 1 else LINE, MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON)
        text(s, L + i * sw + 0.15, 1.56, sw - 0.25, 0.28, t, 7.5, True, WHITE if i == 1 else INK, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    # ② 배치 시뮬레이션(시연 화면)
    y = 1.96; h = 2.36
    pw = 3.55
    box(s, L, y, pw, h, WHITE, MSO_SHAPE.ROUNDED_RECTANGLE, ACC, lw=1.5)
    text(s, L + 0.12, y + 0.07, pw - 0.24, 0.15, '새집 배치 시뮬레이션 · 시연 화면', 7, True, ACC)
    paste_plan(s, L + 0.2, y + 0.28, 0.66)
    box(s, L + pw + 0.06, y + 1.0, 0.3, 0.36, ACC, MSO_SHAPE.RIGHT_ARROW)
    # ③ 배치도가 붙은 작업 지시
    x2 = L + pw + 0.42; w2 = 3.05
    box(s, x2, y, w2, h, WHITE, MSO_SHAPE.ROUNDED_RECTANGLE, LINE)
    text(s, x2 + 0.12, y + 0.07, w2 - 0.24, 0.15, '업체가 받는 작업 지시 · 배치도 첨부', 7, True, ACC)
    text(s, x2 + 0.12, y + 0.25, w2 - 0.24, 0.2, '이사 업체 · 3월 14일(토) 오전', 9.5, True, INK)
    rows = [('거실', '소파 → 남쪽 벽, TV장 → 맞은편'), ('아이 방', '침대 → 왼쪽 벽, 책상·수납장 새로'),
            ('철거·배출', '장난감장, 붙박이장 → 이사 전날'), ('미리 표시', '소파 2,400mm → 사다리차 포함'),
            ('같은 날 오후', '인터넷 설치, 에어컨 설치'), ('다음 날', '책상·수납장 배송·설치'),
            ('인테리어 업체', '같은 배치도로 3/10~12 시공')]
    for i, (k, v) in enumerate(rows):
        field(s, x2 + 0.12, y + 0.49 + i * 0.21, w2 - 0.24, k, v, WARN if k == '미리 표시' else ACC if k == '인테리어 업체' else INK, 0.19, 6.5)
    btn(s, x2 + 0.12, y + h - 0.36, w2 - 0.24, '배치도대로 견적 보내기', 0.24)
    # 추가 비용 근거(작게)
    rx = x2 + w2 + 0.1; rw = R - rx
    text(s, rx, y, rw, 0.3, '배치가 정해지지 않으면\n당일 추가 비용과 다툼', 7, True, SUB, spacing=1.0)
    nums = [('603 → 961건', '서울 이사 피해구제\n(2023→2025)'), ('24.9%', '소규모 이사 피해 중\n추가 비용 요구'), ('20.5%', '청소 피해 중\n추가 비용 요구')]
    for i, (big, d) in enumerate(nums):
        yy = y + 0.38 + i * 0.67
        box(s, rx, yy, rw, 0.61, LIGHT)
        text(s, rx + 0.1, yy + 0.05, rw - 0.15, 0.24, big, 11, True, INK)
        text(s, rx + 0.1, yy + 0.3, rw - 0.15, 0.3, d, 6.5, False, SUB, spacing=1.0)
    bar_msg(s, 4.42, '인테리어 업체와 이사 업체가 같은 배치도로 일하니, 가족은 이삿날 가구 자리를 다시 정하지 않아도 됩니다', LAV, ACC, 10)


def s12_why_us():
    s = content('WHY US', '변경까지 맡기면 이용료를 받고, 바뀐 일정까지 책임집니다',
                '다른 곳은 견적과 가입 때 돈을 받고, 약관에 일정 책임은 고객과 업체에 있다고 적습니다',
                '출처: 이사 일정 조율 경쟁사 상세(12-03: 짐싸·다이사·아정당 약관, 영구크린 누리집·감사보고서 2025(DART), 숨고 고수 안내, 무빙패스 보도), 일정 조율 차별점(12-03). '
                '우리 요금은 BM 가정(청소 10%, 부분시공 3%, 이사 업체 월 구독 15만 원, 변경까지 맡기기 1만~3만 원, 당사 추정). 배치는 시연 화면, 월 20→120건은 5년 BM 단순판')
    c0, c1, c2 = 1.35, 1.75, 1.95
    tw = c0 + c1 + c2
    for j, t in enumerate(['', '돈을 받는 때', '약관에 적힌 일정 책임']):
        text(s, L + [0, c0, c0 + c1][j] + 0.08, 1.58, [c0, c1, c2][j], 0.18, t, 7.5, True, MUTE)
    rows = [('숨고', '고객이 견적을 열람할 때\n업체 캐시 차감', '연결 뒤에는 고객과 업체가 직접'),
            ('다이사', '오더마다 업체가 충전한\n포인트 차감', '“분쟁과 책임은 사업자와\n고객간”(제13조)'),
            ('짐싸', '견적 연결\n(업체 과금 방식 미확인)', '“일정 … 이행에 관한 책임”은\n고객과 파트너(제11조)'),
            ('아정당', '이사 1건 3만 원 후불\n인터넷 가입', '“서비스 미이행에 직접 책임\n없음”(제9조)'),
            ('영구크린', '자사 이사 대금(매출 204.9억 원,\n영업이익률 14.6%)','“중개 플랫폼 … 책임은\n공급자에 있습니다”'),
            ('오늘의집 무빙패스', '멤버십 3만 원 선결제\n이후 쇼핑', '자기 상품 일정만')]
    rh = 0.3
    for i, (a, b, c) in enumerate(rows):
        y = 1.8 + i * (rh + 0.03)
        box(s, L, y, tw, rh, LIGHT)
        text(s, L + 0.08, y, c0 - 0.1, rh, a, 8.5, True, INK, anchor=MSO_ANCHOR.MIDDLE)
        text(s, L + c0 + 0.08, y, c1 - 0.1, rh, b, 7, False, SUB, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
        text(s, L + c0 + c1 + 0.08, y, c2 - 0.1, rh, c, 7, False, SUB, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
    y = 1.8 + 6 * (rh + 0.03)
    box(s, L, y, tw, 0.36, ACC)
    text(s, L + 0.08, y, c0 - 0.1, 0.36, 'ROOMOVE', 10, True, WHITE, anchor=MSO_ANCHOR.MIDDLE)
    text(s, L + c0 + 0.08, y, c1 - 0.1, 0.36, '청소·설치·시공: 완료 뒤 수수료\n이사 업체: 월 구독\n가족: 변경 맡기기 1만~3만 원', 6.3, True, WHITE, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
    text(s, L + c0 + c1 + 0.08, y, c2 - 0.1, 0.36, '일정이 바뀌어도 끝까지\n맞춰야 돈을 받습니다', 8, True, WHITE, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
    # 오른쪽: 차별점 3
    rx = L + tw + 0.15; rw = R - rx
    cards = [('01', '바뀌면 자동으로 조율', '이삿날을 고치면 나머지 일정이 자동으로 조율되고, 바뀐 업체에만 요청 발송', '증명: 변경 1건 매니저 처리 시간'),
             ('02', '어디서 샀든 한 일정표', '직접 파는 상품이 없어, 인테리어 시공부터 인터넷 설치, 다른 곳에서 산 가구 배송까지 한 일정표에서 관리', '증명: 한 집 일정표에 오른 회사 수'),
             ('03', '새집 배치 시뮬레이션대로 옮긴다', '스캔으로 새집 배치를 미리 정하고, 그 배치도를 업체 일정과 작업 지시로 연결', '증명: 배치도대로 놓인 가구 비율 · 시연 화면 단계')]
    for i, (n, k, d, p) in enumerate(cards):
        y = 1.58 + i * 0.77
        hi = i == 0
        box(s, rx, y, rw, 0.72, ACC if hi else LIGHT)
        circle_no(s, rx + 0.1, y + 0.08, n, 0.24, 7, WHITE if hi else ACC)
        if hi: text(s, rx + 0.1, y + 0.08, 0.24, 0.24, n, 7, True, ACC, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
        text(s, rx + 0.42, y + 0.06, rw - 0.5, 0.26, k, 9.5, True, WHITE if hi else INK, anchor=MSO_ANCHOR.MIDDLE)
        text(s, rx + 0.12, y + 0.34, rw - 0.22, 0.24, d, 6.5, False, LAV if hi else SUB, spacing=1.0)
        text(s, rx + 0.12, y + 0.56, rw - 0.22, 0.14, p, 6.5, True, WHITE if hi else ACC)
    # 아래: 자동화 범위 + 무브제 대비
    y0 = 4.2; aw = (tw - 0.1) / 3
    auto = [('MVP에서 자동으로', '여섯 업체 일정 초안과 요청서, 바뀔 때 자동 조율과 변경 요청, 행정 기한 알림', ACC),
            ('MVP에서 사람(매니저)', '업체에 전화해 확정, 못 잡으면 대안 업체 찾기, 당일 문제 창구', INK),
            ('나중에 자동', '업체가 알림으로 바로 수락, 대안 업체와 날짜를 자동 제시', SUB)]
    for i, (k, d, c) in enumerate(auto):
        x = L + i * (aw + 0.05)
        box(s, x, y0, aw, 0.64, None, line=LINE)
        text(s, x + 0.08, y0 + 0.06, aw - 0.16, 0.18, k, 7.5, True, c)
        text(s, x + 0.08, y0 + 0.25, aw - 0.16, 0.38, d, 6.5, False, SUB, spacing=1.0)
    box(s, rx, y0, rw, 0.64, DARK)
    text(s, rx + 0.12, y0 + 0.04, rw - 0.24, 0.18, '무브제와 다른 점', 7, True, GREY1)
    # 12-01 코멘트 대조 ⑥·ⓜ3(사용자 2026-12-03): 자동 조율의 목적을 매니저 처리량으로. 숫자는 5년 BM 단순판 five_year_simple(cap: 사람만 20건, 3년 차 120건)
    text(s, rx + 0.12, y0 + 0.19, rw - 0.2, 0.44, '무브제는 디렉터가 전화로 시간을 맞춥니다. ROOMOVE는 일정을 자동으로 맞추고 매니저는 예외만 맡습니다. '
         '자동 조율은 매니저 1명이 맡는 이사를 늘리려고 씁니다(월 20건 → 120건 목표)', 6.8, True, WHITE, spacing=1.0)


# ════════════════════════ 13~14. 다시 넓힌다 (확장 논리 점검 결과로 바뀔 수 있음: 아래 목록만 고치면 됨) ════════════════════════
PRECEDENTS_SMALL = [  # 반대 근거: 이사가 본업인 회사 (회사, 숫자, 한 줄, 출처)
    ('Updater (미국)', '1건 약 1달러', '2017년 이사 236만 건 처리, 연매출 약 237만 달러', 'ASX 공시 · 당사 계산'),
    ('MoveEasy (미국)', '7,850만 달러', '인수 금액. 인수자가 매출 기여를 ‘중요하지 않은 수준’이라 밝힘', 'AppFolio 10-K FY2024'),
]
PRECEDENTS_BIG = [  # 확장한 곳: 다른 입구를 쥠 (회사, 입구 → 돈, 숫자, 출처)
    ('Porch (미국)', '처음 고객을 만난 곳: 주택 검사관 소프트웨어 → 보험', '보험 매출 2억 6,670만 달러\n= 연결 매출의 55%', 'SEC 10-K FY2025'),
    ('HomeServe (영국)', '처음 고객을 만난 곳: 수도·가스 회사 제휴 → 설비 보증', '유지율 82%, 고객당 약 1.9건\n(제휴처 가구 중 가입은 약 8%)', '연차보고서 2019'),
    ('Frontdoor (미국)', '처음 고객을 만난 곳: 부동산 거래 → 주택 보증 연 갱신', '직접 가입 갱신 74%\n이사 때 끼워 판 계약은 1년 뒤 29%', 'SEC 10-K FY2025'),
    ('아정당 (한국)', '처음 고객을 만난 곳: 인터넷·렌탈 가입 → 이사 연결', '매출 2,195.7억 · 영업이익 166.1억\n판매촉진비가 매출의 54.7%', 'DART 2025'),
]


PERSONA = ('지현네', '38세 맞벌이 · 초등 1학년 아이 · 수도권 아파트 전세 (솔루션 장과 같은 예시 가족)')
SCENES = [  # (때, 지현네 장면) — 확장 순서 변경(사용자 확정 2026-12-03 밤): 관리 먼저, 커머스는 제휴로 나중
    ('전세 계약', '이삿날이 정해짐'),
    ('이사·입주', '업체 여섯 곳 날짜 맞추기'),
    ('입주 뒤 첫 계절', '에어컨·세탁기 세척, 필터 교체'),
    ('살면서 1~2년', '방역, 하자 점검, 작은 고장'),
    ('만기 3~6개월 전', '연장할지, 다음 집으로 갈지'),
]
REPEAT_AT = 2   # 반복이 시작되는 장면 칸(입주 뒤 첫 계절 관리)
ROADMAP = [  # (단계, 이름, 하는 일, 장면 시작·끝 칸, 표시)
    ('지금', '이사 날짜 맞추기', '수도권 한 권역 10~15가구에서 인테리어 부분 시공, 입주청소, 이사, 인터넷·에어컨 설치, 가구·가전 배송 날짜를 맞추고 바뀌면 자동으로 다시 조율. 인터넷 가입·이전 연결도 함께',
     (0, 1), 'now'),
    ('다음 ① · 1년 차 하반기부터', '때 되면 챙기는 관리', '에어컨 청소, 필터 교체, 방역, 하자 보수를 그 집 설비·시공 기록으로 날짜에 맞춰 이사 때 왔던 업체에 다시 연결. 업체 멤버십은 2년 차부터',
     (2, 3), 'next'),
    ('이어서 ③ · 다시 집 구하기로', '다음 이사', '만기에 맞춰 다음 이사를 먼저 안내하고, 다음 집 매물은 중개사 제휴로 연결(직접 중개 안 함)', (4, 4), 'next'),
]
COMMERCE = ('② · 맞춤 추천은 2년 차 제휴(1년 차 0)', '배송 날짜는 처음부터, 가구 자리 맞춤 추천은 2년 차 판매사 제휴')   # 사용자 확정 2026-12-03
CHANNEL = '건설사, 관리회사, 중개사는 고객을 데려오는 통로입니다. 매출은 업체 멤버십과 연결 수수료에서 받습니다'
GATES = ['이사 1건에 남는 돈', '6개월 안 재문의', '12개월 안 재구매', '2년 차에도 유지', '커머스 제휴 연결 주문 수']
OPTION = '다음 집 매물은 ③에서 중개사 제휴로 연결합니다(직접 중개 안 함). 보험은 대리점 제휴, 가전 기기는 만들지 않고 제조사 앱과 연동하며, 위 숫자를 확인한 뒤 빨라도 3년 차'


def s13_roadmap():
    s = content('EXPANSION · 로드맵', '그 기록으로 먼저 에어컨 청소, 필터, 하자 보수를 챙깁니다',
                '입주 반년 뒤부터 이사 때 왔던 업체를 다시 연결하고, 업체 멤버십과 맞춤 추천 제휴는 2년 차에 엽니다',
                '출처: 국토교통부 「2025년도 주거실태조사」(원문), 커머스 대 반복매출(2026-12-03: 숨고 멤버십 SBS Biz 2026-10-29, 영구크린 감사보고서 2025 DART). '
                '페르소나는 예시 가족. ① 이후는 가설, 게이트는 당사 설계')
    # 페르소나 줄
    box(s, L, 1.58, W, 0.28, DARK)
    text(s, L + 0.14, 1.58, 0.8, 0.28, PERSONA[0], 10, True, WHITE, anchor=MSO_ANCHOR.MIDDLE)
    text(s, L + 0.85, 1.58, 4.6, 0.28, PERSONA[1], 8, False, GREY1, anchor=MSO_ANCHOR.MIDDLE)
    text(s, L + 5.2, 1.58, W - 5.34, 0.28, '전세 가구 절반(49.9%)이 최근 2년 안에 이사했고, 임차 평균 거주는 3.7년', 7.5, True, LAV, PP_ALIGN.RIGHT, MSO_ANCHOR.MIDDLE)
    # 시간 축 + 장면
    n = len(SCENES); cw = W / n; ay = 2.2
    line(s, L, ay, R - 0.1, ay, GREY1, 1.5)
    box(s, R - 0.16, ay - 0.08, 0.16, 0.16, GREY1, MSO_SHAPE.ISOSCELES_TRIANGLE).rotation = 90
    for i, (when, scene) in enumerate(SCENES):
        cx = L + i * cw + cw / 2
        rep = i == REPEAT_AT
        d = 0.16 if rep else 0.12
        box(s, cx - d / 2, ay - d / 2, d, d, ACC if i < 2 or rep else DARK, MSO_SHAPE.OVAL)
        text(s, L + i * cw, 1.94, cw, 0.18, when, 8.5, True, ACC if rep else INK, PP_ALIGN.CENTER)
        text(s, L + i * cw, 2.3, cw, 0.16, scene, 6.5, False, SUB, PP_ALIGN.CENTER)
    text(s, L + REPEAT_AT * cw, 2.45, cw, 0.15, '반복매출 시작 지점', 6.5, True, ACC, PP_ALIGN.CENTER)
    # 단계 카드
    for (tag, name, do, (a, b), kind) in ROADMAP:
        x = L + a * cw + 0.04; w = (b - a + 1) * cw - 0.08; y, h = 2.66, 0.98
        now = kind == 'now'
        box(s, x, y, w, h, ACC if now else LIGHT)
        fc = WHITE if now else INK
        text(s, x + 0.1, y + 0.07, w - 0.2, 0.16, tag, 7, True, LAV if now else ACC)
        text(s, x + 0.1, y + 0.25, w - 0.2, 0.24, name, 10.5, True, fc)
        text(s, x + 0.1, y + 0.53, w - 0.2, 0.42, do, 7, False, LAV if now else SUB, spacing=1.0)
    # ② 커머스 제휴(이사 단계 아래) · 고객 통로(관리 단계 아래)
    y2, h2 = 3.7, 0.42
    x, w = L + 0.04, 2 * cw - 0.08
    box(s, x, y2, w, h2, None, line=ACC, dash=True)
    text(s, x + 0.1, y2 + 0.04, w - 0.2, 0.15, COMMERCE[0], 7, True, ACC)
    text(s, x + 0.1, y2 + 0.2, w - 0.2, 0.2, COMMERCE[1], 6.5, False, SUB, spacing=1.0)
    x, w = L + 2 * cw + 0.04, 3 * cw - 0.08
    box(s, x, y2, w, h2, LIGHT)
    text(s, x + 0.1, y2 + 0.04, 0.9, h2 - 0.08, '고객 통로', 7.5, True, INK, anchor=MSO_ANCHOR.MIDDLE)
    text(s, x + 0.95, y2 + 0.04, w - 1.05, h2 - 0.08, CHANNEL, 7, False, SUB, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
    # 게이트 사슬
    gy, gh = 4.2, 0.3
    text(s, L, gy, 1.25, gh, '다음 단계로 가는\n확인 숫자', 7, True, INK, anchor=MSO_ANCHOR.MIDDLE, spacing=0.95)
    gx0 = L + 1.25; gw = (R - gx0) / len(GATES)
    for i, g in enumerate(GATES):
        sh = box(s, gx0 + i * gw, gy, gw + 0.06, gh, DARK if i == 0 else LINE, MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON)
        text(s, gx0 + i * gw + (0.08 if i == 0 else 0.16), gy, gw - 0.2, gh, g, 6.5, True, WHITE if i == 0 else INK, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    box(s, L, 4.6, W, 0.25, None, line=GREY1, dash=True)
    text(s, L + 0.12, 4.6, W - 0.24, 0.25, OPTION, 7.5, True, SUB, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)

WHY_CARE = [  # 왜 커머스가 아니라 관리부터 (근거: 리서치/커머스 대 반복매출 2026-12-03, 5-2절)
    ('커머스를 직접 하면', ['오늘의집은 운반, 창고 임차, 외주에 매출의 16.2%를 쓰고, 2022년 증자 2,315억 원으로 버텼습니다',
                       '영업이익률은 Wayfair 0.1%, 이케아코리아 1.7%, 한샘 약 1.1%입니다',
                       '부담은 재고, 임차 약정, 낮은 이익률입니다'], LIGHT, INK, SUB),
    ('관리 연결은', ['숨고는 업체 연결만으로 영업이익 182.0억 원, 이익률 25.3%를 냈습니다',
                  '숨고 고수는 매달 19.9만 원을 냅니다. 이사는 몇 년에 한 번이어도 업체는 매달 냅니다',
                  'Walmart와 Wayfair도 설치는 Handy와 Angi에 맡겼습니다'], ACC, WHITE, LAV),
]
WHY_CARE_AGAINST = '반대 근거: Angi 매출은 13% 줄었고 Thumbtack은 흑자까지 15년이 걸렸습니다. 국내 재연결률은 공개 수치가 없어 MVP에서 잽니다'


def s14_precedents():
    s = content('EXPANSION · 선례', '크게 큰 회사는 이사 뒤에 해마다 돈을 받는 상품을 붙였습니다',
                'HomeServe는 설비 보증으로 고객의 82%가 해마다 갱신합니다. 이사만 한 Updater는 1건에 약 1달러였습니다',
                '출처: Updater ASX 공시(1건당은 당사 계산), AppFolio·Porch 10-K, Frontdoor 10-K FY2025, HomeServe Annual Report 2019(전체 이야기 근거 점검 2026-12-03 C-1절), 아정네트웍스 2025(DART). '
                '커머스 대 반복매출(2026-12-03): 버킷플레이스·이케아코리아·숨고(DART, 16.2%는 상한값), Wayfair·Angi 10-K, 한샘·숨고 멤버십·Handy·Thumbtack(언론)')
    # 위 왼쪽: 반대 근거
    lw = 3.05; ch = 0.66
    text(s, L, 1.58, lw, 0.2, '이사만 한 회사는 작게 끝났습니다', 9, True, WARN)
    for i, (co, big, d, src) in enumerate(PRECEDENTS_SMALL):
        y = 1.82 + i * (ch + 0.06)
        box(s, L, y, lw, ch, LIGHT)
        text(s, L + 0.12, y + 0.05, 1.5, 0.18, co, 8.5, True, INK)
        text(s, L + lw - 1.6, y + 0.06, 1.48, 0.16, src, 6, False, MUTE, PP_ALIGN.RIGHT)
        text(s, L + 0.12, y + 0.22, 1.25, 0.4, big, 13, True, SUB, anchor=MSO_ANCHOR.MIDDLE)
        text(s, L + 1.4, y + 0.24, lw - 1.5, 0.4, d, 6.5, False, SUB, spacing=1.0)
    # 위 오른쪽: 넓힌 회사
    rx = L + lw + 0.15; rw = R - rx; pw = (rw - 0.08) / 2
    text(s, rx, 1.58, rw, 0.2, '크게 큰 회사: 처음 고객을 만난 곳은 달라도 해마다 받는 상품이 있습니다', 9, True, ACC)
    for i, (co, how, num, src) in enumerate(PRECEDENTS_BIG):
        x = rx + (i % 2) * (pw + 0.08); y = 1.82 + (i // 2) * (ch + 0.06)
        box(s, x, y, pw, ch, LIGHT)
        text(s, x + 0.1, y + 0.05, pw - 0.2, 0.18, co, 8.5, True, INK)
        text(s, x + pw - 1.3, y + 0.06, 1.2, 0.16, src, 6, False, MUTE, PP_ALIGN.RIGHT)
        text(s, x + 0.1, y + 0.22, pw - 0.2, 0.14, how, 6, False, SUB)
        text(s, x + 0.1, y + 0.37, pw - 0.2, 0.28, num.replace('\n= ', ' = ').replace('\n', ', '), 7, True, ACC, spacing=1.0)
    # 아래: 왜 커머스가 아니라 관리부터
    y0 = 3.32
    text(s, L, y0, W, 0.2, '그래서 ROOMOVE도 이사 다음에 관리부터 합니다. 커머스보다 먼저인 이유', 9, True, INK)
    bw = (W - 0.1) / 2
    for i, (k, lines, fill, fc, sc) in enumerate(WHY_CARE):
        x = L + i * (bw + 0.1); y = y0 + 0.24
        box(s, x, y, bw, 0.92, fill)
        text(s, x + 0.14, y + 0.07, bw - 0.28, 0.18, k, 9, True, fc)
        text(s, x + 0.14, y + 0.3, bw - 0.28, 0.6, '\n'.join(lines), 7, i == 1, sc if i == 0 else WHITE, spacing=1.1)
    text(s, L, 4.56, W, 0.3, WHY_CARE_AGAINST, 7.5, True, WARN, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)

# ════════════════════════ 21~24. BM (2026-12-03 밤 v5: 산출물/charts/ROOMOVE IR BM v3 장표값 2026-12-03.md·json, 모두 당사 추정) ════════════════════════
# 이사 업체는 월 구독(계약 건마다 받지 않음, 개정 화물법 제34조의7, 리서치/화물법 수수료 규정 정밀 확인 2026-12-03: 월 정액 구독 '허용 쪽')
BM_SRC = ('자료: 당사 추정(3개년 BM v5, IR BM v3 장표값 2026-12-03). 법적 판단은 화물법 수수료 규정 정밀 확인(2026-12-03, 법률 자문 아님): 이사 업체 월 구독은 허용 쪽, '
          '가족 이용료는 회색(국토부 질의 예정), 개정 화물법 2027-09-23 시행. 사용자 확정 전 기본값: 멤버십 2년 차, 관리 수수료 1년 차 하반기, 이용료 시험가 2만 원')
BM_ROWS = [  # (단계, 돈 내는 쪽, 무엇에, 얼마(가정), 시작) — 장표값 1절
    ('①', '입주청소·에어컨 설치 업체', '일이 끝난 뒤 연결 수수료', '청소 35만 원, 에어컨 30만 원의 10%', '1년 차'),
    ('①', '인테리어 부분 시공 업체', '일이 끝난 뒤 연결 수수료', '시공 400만 원의 3%', '1년 차'),
    ('①', '가족(원할 때만)', '변경까지 맡기기 이용료', '시험가 2만 원, 이사 고객의 20%', '1년 차'),
    ('①', '통신 대리점', '인터넷 설치·가입 연결', '1건 5만 원, 이사 고객의 40%', '1년 차'),
    ('①', '이사 업체', '월 구독(계약 건수와 무관)', '월 15만 원', '2년 차'),
    ('②', '세척·방역·점검 업체', '관리 연결 수수료 + 월 멤버십(2년 차)', '관리 1회 6.36만 원의 10% + 월 9.9만 원', '1년 차 하반기'),
    ('②', '보수 업체·렌탈사', '설비 보수·렌탈 연결(1회)', '보수 480만 원의 3%, 렌탈 1건 3만 원', '2년 차'),
    ('③', '가구·가전 판매자', '맞춤 추천 제휴(배송일 맞춤)', '주문의 3%', '2년 차'),
]
BM_Y3 = [('청소·에어컨·시공 수수료', 2.39), ('인터넷 연결', 0.70), ('이사 업체 월 구독', 0.38), ('맞춤 추천 제휴', 0.37), ('가족 이용료', 0.14), ('입주 뒤 관리·보수·렌탈', 0.13)]   # 기본안 3년 차(억 원)


def bm_tag(s):
    box(s, R - 1.35, 0.36, 1.35, 0.26, LAV, MSO_SHAPE.ROUNDED_RECTANGLE)
    text(s, R - 1.35, 0.36, 1.35, 0.26, '당사 추정', 8, True, ACC, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)


def s15_bm():
    s = content('BUSINESS MODEL', '가족은 일정표를 무료로 쓰고, 돈은 일을 받은 업체가 냅니다',
                '이사 업체에게는 계약 건마다 받지 않고 월 구독으로 받습니다(개정 화물법). 가족은 변경까지 맡길 때만 냅니다', BM_SRC)
    bm_tag(s)
    cw = [0.4, 1.7, 1.75, 2.05, 1.05]
    hdr = ['', '돈 내는 쪽', '무엇에', '얼마(가정)', '시작']
    tw = sum(cw); x = L
    for j, h in enumerate(hdr):
        text(s, x + 0.06, 1.56, cw[j], 0.18, h, 7.5, True, MUTE); x += cw[j]
    rh = 0.27
    for i, row in enumerate(BM_ROWS):
        y = 1.76 + i * (rh + 0.03)
        fam = row[1].startswith('가족')
        box(s, L, y, tw, rh, LAV if fam else LIGHT)
        x = L
        for j, t in enumerate(row):
            text(s, x + 0.06, y, cw[j] - 0.08, rh, t, 8.5 if j == 0 else 7, j in (0, 1), ACC if (j == 0 or fam) else (INK if j == 1 else SUB),
                 anchor=MSO_ANCHOR.MIDDLE, spacing=1.0); x += cw[j]
    text(s, L, 1.76 + len(BM_ROWS) * (rh + 0.03), tw, 0.16, '① 이사 때   ② 입주 뒤 반복   ③ 맞춤 추천 커머스   ·   매물·보험·기기 연동은 3개년 숫자에 넣지 않음', 6.5, False, MUTE)
    # 오른쪽: 3년 차 매출 구성(기본안)
    rx = L + tw + 0.15; rw = R - rx
    box(s, rx, 1.56, rw, 2.66, DARK)
    text(s, rx + 0.12, 1.62, rw - 0.24, 0.2, '3년 차 매출(기본안)', 8, True, GREY1)
    text(s, rx + 0.12, 1.84, rw - 0.24, 0.4, '4.10억 원', 18, True, WHITE)
    for i, (k, v) in enumerate(BM_Y3):
        y = 2.3 + i * 0.31
        text(s, rx + 0.12, y, rw - 0.24, 0.16, k, 6.8, False, GREY1)
        bw = (rw - 0.75) * v / 2.39
        box(s, rx + 0.12, y + 0.16, max(bw, 0.03), 0.11, ACC if i == 0 else GREY2)
        text(s, rx + 0.16 + bw, y + 0.1, 0.55, 0.2, f'{v:.2f}', 7.5, True, WHITE)
    bar_msg(s, 4.38, '일정표, 새집에 가구 미리 놓아 보기, 업체 추천은 무료입니다. 이 매출 줄을 언제, 무엇을 확인하고 여는지 보겠습니다', DARK, WHITE, 9.5)


# 액션 플랜(2026-12-03 사용자 "NeedUs 장표에 액션플랜이 있던데 BM 설명할 때 좋을 것 같다"). BM 수익원 장 바로 뒤.
# NeedUs 구조만 참고: 1/3/5 로드맵(시기 열 × 단계 이름·매출 줄·목표 지표) + 1년 액션플랜(시기 축 × 할 일). 문구는 베끼지 않음.
# 값: 산출물/ROOMOVE 5년 BM 단순판 2026-12-03.xlsx(기본안, 장표값 md 0절). 매출 줄 시작 시기는 BM_ROWS·단순판과 1:1.
# 역할 나눔: 이 장 = 5년 전체 순서와 게이트, 맺음 장(s19_close) = 첫 칸(다음 6개월) 상세
ACTION = [  # (시기, 할 일, 새로 여는 매출 줄, 다음 단계를 여는 숫자, 사람·이사·매출(기본안))
    ('0~6개월 · MVP', '수도권 한 권역 10~15가구의 여섯 업체 날짜를 맞추고, 바뀌면 다시 조율합니다',
     '① 청소·에어컨·부분 시공 연결 수수료, 인터넷 가입 연결, 가족 이용료 시험(2만 원)',
     '이사 1건 공헌이익 0보다 큼', '고정 4명, 매니저 1명'),
    ('6~12개월', '같은 권역에서 이사를 늘리고, 입주 반년 된 가족에게 이사 때 왔던 업체를 다시 연결합니다',
     '② 세척·방역·점검 업체 관리 연결 수수료',
     '6개월 안 재문의', '1년 차 이사 154건\n매출 약 0.1억 원'),
    ('2년 차', '수도권으로 넓히고, 중개사·관리회사 제휴로 가족을 데려옵니다',
     '① 이사 업체 월 구독, ② 관리 업체 월 멤버십, ③ 가구·가전 맞춤 추천 제휴(주문의 3%)',
     '12개월 안 재구매', '고정 5명, 매니저 약 4명\n이사 1,106건, 매출 1.3억 원'),
    ('3년 차', '제휴로 오는 이사를 늘리고, 매니저는 예외만 맡도록 조율을 자동화합니다',
     '새 줄 없이 ①~③을 키웁니다. 이사 건수는 SOM 연 3,510건에서 멈춥니다',
     '관리 고객 2년 차에도 유지', '고정 6명, 매니저 약 9명\n이사 3,510건, 매출 4.1억 원'),
    ('4~5년 차', '만기를 앞둔 가족에게 다음 이사를 먼저 안내하고, 다음 집 매물은 중개사 제휴로 잇습니다',
     '④ 다음 이사 재이용, ⑤ 중개사 월 정액 제휴료(10곳 → 20곳, 직접 중개 안 함)',
     '다음 이사 재이용', '인원과 이사 건수는 그대로\n매출 4.5억 → 4.9억 원'),
]


def s15a_action():
    s = content('BUSINESS MODEL · 액션 플랜', '앞 단계 숫자를 확인한 뒤에 다음 매출을 엽니다',
                '이사 건수가 멈추는 4~5년 차에는 이미 이사한 가족에게서 매출이 늘어납니다',
                '자료: 당사 추정(5년 BM 단순판 2026-12-03, 기본안). 매니저 수 = 이사 건수 ÷ (1명 월 처리 건수 × 12). '
                '흑자 조건에서는 3년 차 고정 4명, 매니저 약 4명. 5년 차 매출 중 이미 이사한 가족 몫 28%. 통과 기준은 첫 측정 뒤 정하고, 보험·기기 연동은 다섯 숫자를 본 뒤 정한다')
    bm_tag(s)
    lw = 0.92; n = len(ACTION); cw = (W - lw) / n; x0 = L + lw
    # 시기 띠(셰브런, 첫 칸만 진하게)
    y = 1.6; hh = 0.3
    for i, a in enumerate(ACTION):
        sh = box(s, x0 + i * cw, y, cw + (0.06 if i < n - 1 else 0), hh, DARK if i == 0 else LINE, MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON)
        text(s, x0 + i * cw + (0.06 if i == 0 else 0.16), y, cw - 0.2, hh, a[0], 8, True, WHITE if i == 0 else INK, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    text(s, L, y, lw - 0.06, hh, '시기', 7.5, True, MUTE, anchor=MSO_ANCHOR.MIDDLE)
    rows = [('할 일', 0.6, 1, LIGHT, INK, 7, False), ('새로 여는\n매출 줄', 0.62, 2, LAV, ACC, 7, True),
            ('다음 단계를\n여는 숫자', 0.36, 3, None, INK, 7.5, True), ('사람 · 이사 · 매출\n(기본안)', 0.5, 4, LIGHT, SUB, 7, False)]
    y += hh + 0.07
    for k, (lab, rh, j, fill, fc, sz, bold) in enumerate(rows):
        text(s, L, y, lw - 0.06, rh, lab, 7.5, True, ACC if j == 2 else INK, anchor=MSO_ANCHOR.MIDDLE, spacing=0.95)
        for i, a in enumerate(ACTION):
            x = x0 + i * cw + 0.03; w = cw - 0.06
            if j == 3:   # 게이트: 둥근 칸, 첫 칸만 진하게
                box(s, x, y + 0.03, w, rh - 0.06, DARK if i == 0 else WHITE, MSO_SHAPE.ROUNDED_RECTANGLE, None if i == 0 else ACC)
                text(s, x + 0.04, y + 0.03, w - 0.08, rh - 0.06, a[j], sz, True, WHITE if i == 0 else ACC, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, spacing=0.95)
                if i < n - 1: box(s, x + w - 0.005, y + rh / 2 - 0.05, 0.07, 0.1, ACC, MSO_SHAPE.ISOSCELES_TRIANGLE).rotation = 90
            else:
                box(s, x, y, w, rh, fill)
                text(s, x + 0.06, y, w - 0.12, rh, a[j], sz, bold, fc, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
        y += rh + 0.05
    text(s, x0, y - 0.02, W - lw, 0.18, f'첫 칸(다음 6개월)은 {NO["s19_close"]}장에서 자세히 말씀드립니다', 6.5, False, MUTE, PP_ALIGN.LEFT)
    bar_msg(s, 4.38, '첫 숫자는 이사 1건에서 돈이 남는지입니다. 3년 차 기준으로 1건을 보겠습니다', DARK, WHITE, 9.5)


UNIT_REV = [('입주청소 업체', '22,050'), ('인테리어 부분 시공 업체', '32,400'), ('에어컨 설치 업체', '13,500'), ('인터넷 가입 연결', '20,000'),
            ('이사 업체 월 구독(1건당 환산)', '10,769'), ('맞춤 추천 제휴', '8,880'), ('가족 이용료', '4,000')]
UNIT_COST = [('정산·분쟁 충당·운영비', '−5,232'), ('결제 수수료', '−71'), ('매니저비(1명 월 33건)', '−69,000')]


def s16_unit():
    s = content('UNIT ECONOMICS', '이사 1건에 약 11만 원을 벌고, 약 3.7만 원이 남습니다',
                '처리비를 뺀 몫입니다. 같은 이사도 제휴로 오면 남고, 광고로 오면 아직 손해입니다(3년 차, 기본안)',
                BM_SRC.replace('자료: 당사 추정(3개년 BM v5, IR BM v3 장표값 2026-12-03).', '자료: 당사 추정(3개년 BM v5, IR BM v3 장표값 2026-12-03). 월 120건은 5년 BM 단순판.').replace('정밀 확인(2026-12-03, 법률 자문 아님)', '정밀 확인(12-03, 법률 자문 아님)'))
    bm_tag(s)
    lw = 4.3
    text(s, L, 1.56, lw, 0.2, '이사 1건 매출(원)', 8, True, MUTE)
    for i, (k, v) in enumerate(UNIT_REV):
        y = 1.76 + i * 0.205
        box(s, L, y, lw, 0.19, LIGHT)
        text(s, L + 0.1, y, lw - 1.3, 0.19, k, 7.3, False, INK, anchor=MSO_ANCHOR.MIDDLE)
        text(s, L + lw - 1.2, y, 1.1, 0.19, v, 7.5, True, INK, PP_ALIGN.RIGHT, MSO_ANCHOR.MIDDLE)
    y = 1.76 + len(UNIT_REV) * 0.205
    box(s, L, y, lw, 0.24, DARK)
    text(s, L + 0.1, y, 2.0, 0.24, '매출 합계', 8, True, WHITE, anchor=MSO_ANCHOR.MIDDLE)
    text(s, L + lw - 1.2, y, 1.1, 0.24, '111,599', 9, True, WHITE, PP_ALIGN.RIGHT, MSO_ANCHOR.MIDDLE)
    for i, (k, v) in enumerate(UNIT_COST):
        yy = y + 0.3 + i * 0.205
        text(s, L + 0.1, yy, lw - 1.3, 0.19, k, 7.3, False, SUB, anchor=MSO_ANCHOR.MIDDLE)
        text(s, L + lw - 1.2, yy, 1.1, 0.19, v, 7.5, True, WARN, PP_ALIGN.RIGHT, MSO_ANCHOR.MIDDLE)
    # 살릴 옛 멘트(12-01 코멘트 ⓜ5, 사용자 2026-12-03): 매니저 처리량 → 1건 처리비. 월 230만 원 ÷ 120건 = 19,167원(5년 BM 단순판 3년 차 cap, 당사 계산)
    box(s, L, 4.1, lw, 0.25, LAV)
    text(s, L + 0.1, 4.1, lw - 0.2, 0.25, '가장 큰 비용은 매니저비입니다. 1명이 월 120건을 맡으면 1건 약 1.9만 원입니다(위 표는 월 33건)',
         6.6, True, ACC, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
    rx = L + lw + 0.2; rw = R - rx
    cards = [('처리비를 뺀 몫', '확보비 빼기 전', '+37,296원', ACC, WHITE, LAV),
             ('제휴로 데려온 고객', '확보비 20,256원을 빼면', '+17,040원', LAV, ACC, SUB),
             ('광고로 데려온 고객', '확보비 185,185원을 빼면', '−147,889원', LIGHT, WARN, SUB)]
    for i, (k, d, v, fill, vc, dc) in enumerate(cards):
        y = 1.56 + i * 0.86
        box(s, rx, y, rw, 0.78, fill)
        text(s, rx + 0.15, y + 0.08, rw - 0.3, 0.2, k, 9, True, WHITE if fill == ACC else INK)
        text(s, rx + 0.15, y + 0.29, rw - 0.3, 0.16, d, 7, False, dc)
        text(s, rx + 0.15, y + 0.4, rw - 0.3, 0.36, v, 18, True, vc, PP_ALIGN.RIGHT, MSO_ANCHOR.MIDDLE)
    bar_msg(s, 4.38, '제휴로 온 고객은 1건에 돈이 남고, 광고로 온 고객은 아직 손해입니다. 3년으로 늘려 보면 이렇습니다', DARK, WHITE, 9.5)


Y3_BASE = [('매출', '0.14', '1.27', '4.10'), ('영업손익', '−3.35', '−4.98', '−6.47'), ('누적 영업손익', '−3.35', '−8.33', '−14.80'), ('이사 건수(그중 제휴)', '154', '1,106(332)', '3,510(1,755)')]
Y3_FLIP = [('매출', '0.14', '2.04', '5.66'), ('영업손익', '−3.35', '−3.09', '+0.20'), ('누적 영업손익', '−3.35', '−6.43', '−6.24'), ('이사 건수(그중 제휴)', '154', '1,290(516)', '3,510(2,808)')]
FLIP = [('01', '제휴로 오는 이사 80%', '50% → 80%(제휴처 24곳 → 36곳), 광고 1건 확보비 18.5만 → 9.3만 원'),
        ('02', '매니저 1명 월 80건', '33건 → 80건, 조율은 자동이고 매니저는 예외만'),
        ('03', '업체 수수료를 업계 범위 안에서', '청소 10% → 20%, 부분 시공 3% → 5%(2년 차부터)'),
        ('04', '고정 인력 4명 유지', '4·5·6명 → 3년 차까지 4명')]


def s17_3y():
    s = content('FINANCIALS', '지금 가정으로는 3년 차에 6.5억 원 적자입니다',
                '네 가지 계획 목표를 함께 맞추면 이사 건수를 늘리지 않고도 3년 차 매출 5.7억 원에서 흑자로 바뀝니다',
                '자료: 당사 추정(3개년 BM v5, IR BM v3 장표값 2026-12-03). 인건비 포함(고정 1명 월 550만 원, 매니저 1명 월 230만 원). '
                '두 안 모두 3년 차 이사는 SOM(타깃 35.1만 가구의 1%, 연 3,510건) 안. 흑자 조건에서 고정비를 메우는 이사는 약 3,280건. 3년 누적은 흑자 조건에서도 −6.2억 원(필요 자금의 하한)')
    bm_tag(s)
    tw = 5.0; cw = [1.55, 1.15, 1.15, 1.15]
    def table(y0, title, rows, hi):
        text(s, L, y0, tw, 0.2, title, 8.5, True, ACC if hi else SUB)
        x = L
        for j, h in enumerate(['억 원', '1년 차', '2년 차', '3년 차']):
            text(s, x + 0.06, y0 + 0.2, cw[j] - 0.1, 0.16, h, 7, True, MUTE, PP_ALIGN.LEFT if j == 0 else PP_ALIGN.RIGHT); x += cw[j]
        for i, r in enumerate(rows):
            y = y0 + 0.38 + i * 0.2
            box(s, L, y, tw, 0.18, LAV if (hi and i == 1) else LIGHT)
            x = L
            for j, t in enumerate(r):
                neg = t.startswith('−'); pos = t.startswith('+')
                text(s, x + 0.06, y, cw[j] - 0.1, 0.18, t, 7.3, j == 0 or i == 1, WARN if neg else (ACC if pos else INK),
                     PP_ALIGN.LEFT if j == 0 else PP_ALIGN.RIGHT, MSO_ANCHOR.MIDDLE); x += cw[j]
    table(1.56, '기본안(지금 근거로 둔 값)', Y3_BASE, False)
    table(2.82, '흑자 조건(오른쪽 네 목표를 함께 맞춘 경우)', Y3_FLIP, True)
    rx = L + tw + 0.2; rw = R - rx
    text(s, rx, 1.56, rw, 0.2, '흑자로 바뀌는 조건 4개(계획 목표)', 8.5, True, ACC)
    for i, (n, k, d) in enumerate(FLIP):
        y = 1.8 + i * 0.63
        box(s, rx, y, rw, 0.57, LIGHT)
        circle_no(s, rx + 0.1, y + 0.08, n, 0.26, 7.5)
        text(s, rx + 0.44, y + 0.04, rw - 0.5, 0.26, k, 9, True, INK, anchor=MSO_ANCHOR.MIDDLE)
        text(s, rx + 0.44, y + 0.3, rw - 0.5, 0.26, d, 6.8, False, SUB, spacing=1.0)
    bar_msg(s, 4.38, '넷 중 하나만으로는 적자입니다. 그런데 가족 1곳을 5년으로 보면, 어디서 데려왔는지가 더 크게 갈립니다', DARK, WHITE, 9.5)
    text(s, L, 4.8, W, 0.18, '비교: 국내 주거·생활 플랫폼은 흑자까지 숨고 8년, 오늘의집 10년(DART)', 7.5, False, SUB, PP_ALIGN.CENTER)
    return s


# 24. LTV 계단(BM v5 코호트·LTV 시트, 장표값 6절): 이사한 해 포함 5년, 3년 차 조건, 원
LTV_STEPS = [('① 이사 날짜 맞추기', '이사한 해', 28594, 28594),
             ('② + 입주 뒤 관리·보수·렌탈', '5년', 16079, 44673),
             ('③ + 맞춤 추천 제휴', '5년', 23707, 68380)]
LTV_NEXT = ('④ + 다음 이사 재이용(참고)', 6863, 75243)


def s17b_ltv():
    s = content('LTV', '제휴로 온 가족 1곳은 5년간 확보비의 3배 넘게 남깁니다',
                '이사 1건 몫에 관리와 맞춤 추천이 붙어 5년 공헌이익이 2.9만 원에서 6.8만 원이 됩니다',
                '자료: 당사 추정(3개년 BM v5 코호트·LTV 시트, 기본안 3년 차 조건, 이사한 해 포함 5년 공헌이익). 관리 고객 연 유지율 약 78%(가정). '
                '④는 미국 실제 재이용 24%(언론 인용)라 근거가 약해 참고로만. 국내 재연결률은 MVP에서 6개월 재문의·12개월 재구매로 잰다')
    bm_tag(s)
    lw = 5.1
    text(s, L, 1.58, lw, 0.2, '가족 1곳이 5년 동안 남기는 돈(공헌이익, 누적, 원)', 8.5, True, SUB)
    mx = 75243; bx = L + 2.1; bwm = lw - 2.1 - 0.75
    for i, (k, when, add, cum) in enumerate(LTV_STEPS + [(LTV_NEXT[0], '참고', LTV_NEXT[1], LTV_NEXT[2])]):
        y = 1.86 + i * 0.52; ref = i == 3
        text(s, L, y, 2.05, 0.24, k, 8.5, True, MUTE if ref else INK, anchor=MSO_ANCHOR.MIDDLE)
        text(s, L, y + 0.24, 2.05, 0.18, f'{when} · +{add:,}원', 6.8, False, MUTE if ref else SUB)
        prev = 0 if i == 0 else (LTV_STEPS + [(0, 0, 0, LTV_NEXT[2])])[i - 1][3]
        w0 = bwm * prev / mx; w1 = bwm * cum / mx
        if w0: box(s, bx, y + 0.06, w0, 0.3, LINE)
        box(s, bx + w0, y + 0.06, w1 - w0, 0.3, None if ref else (ACC if i == 0 else LAV), line=GREY1 if ref else None, dash=ref)
        text(s, bx + w1 + 0.06, y + 0.06, 0.75, 0.3, f'{cum:,}', 9 if not ref else 8, True, MUTE if ref else (ACC if i == 2 else INK), anchor=MSO_ANCHOR.MIDDLE)
    # 오른쪽: 채널별 LTV ÷ 확보비
    rx = L + lw + 0.2; rw = R - rx
    text(s, rx, 1.58, rw, 0.2, '5년 공헌이익(①~③) ÷ 1건 확보비', 8.5, True, SUB)
    cards = [('제휴로 데려온 가족', '확보비 20,256원', '3.38배', '흑자 조건 7.79배', ACC, WHITE, LAV),
             ('광고로 데려온 가족', '확보비 185,185원', '0.37배', '흑자 조건 1.71배', LIGHT, WARN, SUB)]
    for i, (k, d, v, v2, fill, vc, dc) in enumerate(cards):
        y = 1.86 + i * 1.08
        box(s, rx, y, rw, 0.98, fill)
        text(s, rx + 0.15, y + 0.08, rw - 0.3, 0.2, k, 9.5, True, WHITE if fill == ACC else INK)
        text(s, rx + 0.15, y + 0.3, rw - 0.3, 0.16, d, 7, False, dc)
        text(s, rx + 0.15, y + 0.42, rw - 0.3, 0.4, v, 24, True, vc, PP_ALIGN.RIGHT, MSO_ANCHOR.MIDDLE)
        text(s, rx + 0.15, y + 0.78, rw - 0.3, 0.16, v2, 7, True, dc, PP_ALIGN.RIGHT)
    bar_msg(s, 4.38, '그래서 광고보다 제휴로 데려오는 데 먼저 씁니다. 이 숫자들이 맞는지 확인할 가설은 셋입니다', DARK, WHITE, 9.5)


# ════════════════════════ 18~19. 출구 · 마무리 ════════════════════════
def s18_exit():
    s = content('부록 · 출구', '아정당은 기업가치 약 3,000억 원으로 인수됐습니다',
                '아정당은 이사 때 인터넷 가입을 연결하던 회사이고, 해외에서는 Porch가 상장했습니다',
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
    text(s, L, 4.6, W, 0.22, '사 가는 쪽은 같은 업계 플랫폼과 사모펀드이고, 이사 고객을 가진 회사를 삽니다', 9.5, True, INK, PP_ALIGN.CENTER)


def s19_close():
    s = content('NEXT', '다음 6개월, 수도권 한 권역 10~15가구로 세 숫자를 확인합니다',
                '고객이 편해지는지, 운영을 감당할 수 있는지, 1건에 돈이 남는지 숫자로 답합니다',
                '목표 값은 첫 측정 뒤 정한다(가족 연락 수 기준값은 심사 전 10명 면담·입주 예정자 설문으로 먼저 잼). 1건 공헌이익 목표 > 0, 처리 시간은 첫 5건 → 다음 10건 비교. '
                '예산: MVP 6개월 예산(2026-12-03, 5년 BM 단순판 단가, 당사 추정) 1.7억~2.0억 원 중 높은 쪽, 인건비(고정 4명·매니저 1명) 약 1.5억 원 포함')
    proofs = [('01', '가족이 직접 한 업체 연락 수', '인테리어부터 가구 배송까지 여섯 곳,\n“전화 여섯 통 → 확인 한 번”을 실제 숫자로', '목표: 첫 측정 뒤'),
              ('02', '일정 변경 1건 처리 시간', '바뀔 때 다시 맞추는 일이\n감당할 만한 비용인지', '첫 5건 → 다음 10건 감소'),
              ('03', '이사 1건 공헌이익', '1건에서 돈이 남는지', '0보다 크게')]
    pw = (W - 0.16) / 3
    for i, (n, k, d, t) in enumerate(proofs):   # 2026-12-03: 요청 줄을 넣으려고 카드 높이를 줄임
        x = L + i * (pw + 0.08)
        box(s, x, 1.6, pw, 1.32, LIGHT)
        circle_no(s, x + 0.15, 1.68, n, 0.28, 8)
        text(s, x + 0.5, 1.68, pw - 0.6, 0.28, k, 11, True, INK, anchor=MSO_ANCHOR.MIDDLE)
        text(s, x + 0.15, 2.04, pw - 0.3, 0.42, d, 8.5, False, SUB, spacing=1.05)
        box(s, x + 0.15, 2.56, pw - 0.3, 0.26, LAV, MSO_SHAPE.ROUNDED_RECTANGLE)
        text(s, x + 0.15, 2.56, pw - 0.3, 0.26, t, 8.5, True, ACC, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    # 요청 줄(12-01 코멘트 대조 ⑦, 사용자 2026-12-03). 금액은 리서치/시뮬레이션/MVP 6개월 예산 2026-12-03 '덱에 쓸 한 줄'
    box(s, L, 3.0, W, 0.4, WHITE, line=ACC, lw=1.25)
    text(s, L + 0.15, 3.0, 1.75, 0.4, '이번에 요청드리는 것', 9.5, True, ACC, anchor=MSO_ANCHOR.MIDDLE)
    text(s, L + 1.9, 3.0, W - 2.0, 0.4, '다음 6개월, 약 2억 원(인건비 약 1.5억 원 포함), 수도권 한 권역 10~15가구, 계열사 실험 1건\n(고객이 동의하면 대한통운 배송일을 이삿날에 맞춥니다)',
         8.5, True, INK, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
    box(s, L, 3.5, W, 1.3, DARK)
    # 살릴 옛 멘트(12-01 코멘트 ⓜ1): 10장 지현네 말을 맺음에서 한 번 되받음
    text(s, L, 3.6, W, 0.24, '“맡길 업체는 넘치는데, 날짜를 같이 맞춰 줄 곳이 없네요”라던 가족에게, 이삿날 하나로 여섯 업체 날짜를 맞춰 드립니다', 9, True, LAV, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    text(s, L, 3.88, W, 0.42, 'ROOMOVE는 ' + ' '.join(IDENTITY), 13, True, WHITE, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, spacing=1.0)
    text(s, L + 0.2, 4.34, W - 0.4, 0.4, '돈은 주로 업체에서 받습니다. 이사 업체는 월 구독, 다른 업체는 일이 끝난 뒤 수수료, 입주 뒤에는 관리 업체 멤버십입니다. 맞춤 추천 제휴는 2년 차부터, 다음 집 매물은 중개사 제휴로 잇습니다', 8, True, GREY1, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE, spacing=1.0)


# ════════════════════════ 부록 ════════════════════════
def a1_sources():
    s = content('부록 · 출처', '숫자별 출처와 근거 강도',
                '공식 통계와 공시는 원문이나 원문을 인용한 보도로 확인했고, 업체 자료와 예시는 따로 표시했습니다',
                '근거 파일: 리서치/ 2026-12-02~03 문서(왜 이사부터·논리·보강, 경쟁사 상세, 차별점, 반복매출 근거, 주거 돈의 흐름 검증 등)')
    rows = [('30년 넘은 주택 30.6% · 맞벌이 48.6% · 시간 부족 78%', 's02a_why_spend', '인구주택총조사 2025 · 맞벌이 통계(언론 인용) · 생활시간조사 2024', '공식 통계'),
            ('건조기 12→46% · 코웨이 647→824만 · 피해구제 467→795건 · 61.6%', 's02a_why_spend', '한국갤럽 마켓70 · 코웨이 3분기보고서(DART) · 소비자원 · 숨고 조사', '조사기관 원문 · 공시 · 공식 · 업체 자료'),
            ('약 28조 원 · 업체 수 약 1.5배(실내장식 +50.2%)', 's02_market', '가계동향조사 2025 연간 × 일반가구 · 국세청 100대 생활업종(세정일보 인용)', '공식 통계 · 당사 계산'),
            ('한 집 184만 원 · 41조(이사 11만·중개보수 16만·인테리어 33만)', 's02_market', '국토부 주택통계 · 인구이동통계 · 숨고 견적 · 건설정책연구원(2017)', '당사 추정(인테리어가 가장 약함)'),
            ('숨고 4.7배 · 아정당 4.3배 · 한샘 −21.8%', 's03_shift', '감사보고서·공시(DART)', '공시'),
            ('온라인 가구 +2.5% · 가사서비스 −25.7%', 's03_shift s02a_why_spend', '온라인쇼핑동향 · 가계동향(국가데이터처)', '공식 통계'),
            ('경쟁 34곳(국내외 18 + 해외 11 + 추가 5) · 무브제 · MoveAI · KallyAI · 약관', 's04_gap s12_why_us', '이사 일정 조율 경쟁사 상세 · 시장 좁히기 · 전체 이야기 근거 점검(12-03)', '약관 · 업체 자료 · 당사 정리'),
            ('이사 611.8만 명 · 혼인 24.0만 건 · 출생 25.5만 명', 's05b_why_often', '국내인구이동통계 · 혼인·출생 통계 2025(언론 인용)', '공식 통계(단위 다름)'),
            ('월세 58.2% · 전세 49.9% · 임차 평균 3.7년', 's05b_why_often s13_roadmap', '「2025년도 주거실태조사」', '공식 통계'),
            ('당근 검색 약 2배 · 이사 관련 업체 전환 +73% · 3개월 창 · 27~30%', 's05b_why_often', '당근 보도자료(2024-10) · Verplanken & Roy 2016 · Epsilon 2012', '회사 발표 · 논문 · 업체 설문(해외)'),
            ('업계 강자 확장 연표(오늘의집·한샘·홈닉·LG·직방)', 's03b_incumbents s14b_bookend', '감사보고서(DART) · 회사 발표 · 언론', '공시 · 언론'),
            ('80.9% · 87.6% · 65.7% · 81.5% · 42.4%', 's05a_space_change s07_problem s20b_cycle', '엠브레인 이사(2019-12)·홈인테리어(2025) 조사 · 한국주거학회 논문(2026)', '설문(이사 조사 오래됨)'),
            ('“하나 맞추면 하나가 틀어지는 느낌”', 's07_problem', '맘카페 공개 글(소비자 언어 2026-12-03)', '고객 글(1건)'),
            ('25.2% · 26.4% · 24.9% · 20.5% · 603 → 961건', 's07_problem s10_aha s11_house', '소비자원 자료 인용 보도 · 서울시 누리집', '언론(원문 확인 필요) · 공식 자료'),
            ('숨고 고수 월 19.9만 원 · 영업이익 182.0억 원(25.3%)', 's14_precedents s18a_hypotheses', 'SBS Biz(2026-10-29) · 브레이브모바일 2025(DART)', '언론 · 공시'),
            ('오늘의집 16.2% · 증자 2,315억 · 커머스 이익률 0.1~1.7%', 's14_precedents', '버킷플레이스·이케아코리아(DART), Wayfair 10-K, 한샘(언론)', '공시 · 당사 계산(상한값)'),
            ('영구크린 204.9억 · 14.6% · Angi −13% · Thumbtack 15년', 's04_gap s12_why_us s14_precedents', '영구크린 2025(DART), Angi 10-K FY2025, 회사 발표', '공시 · 언론 인용'),
            ('아정당 2,195.7억·166.1억 · 54.7%', 's03_shift s14_precedents', '아정네트웍스 감사보고서 2025(DART)', '공시'),
            ('Updater 1건 약 1달러 · MoveEasy 7,850만 달러', 's05_why_entry s14_precedents', 'ASX 공시 · AppFolio 10-K', '공시 · 당사 계산'),
            ('HomeServe 82%·1.9건 · Frontdoor 74%·29% · Porch 55% · KE 154억 위안', 's12b_bridge s14_precedents s18a_hypotheses', '연차보고서 2019 · SEC 10-K(FY2025) · KE 실적', '공시 · 당사 계산(1.9건)'),
            ('직방 홈IoT 사업양수 현금 770억 원 · 하드웨어 매출 448 → 379억 원', 's20b_cycle', '직방 감사보고서 2022·2025(DART)', '공시'),
            ('아정당 약 3,000억·51%', 's18_exit', 'DART · 인수 보도(2026-01)', '공시·언론'),
            ('숨고 8년 · 오늘의집 10년', 's17_3y', 'DART(기존 노트)', '공시'),
            ('BM 숫자(매출·손익·1건·LTV·액션 플랜·첫 시장 3,510건·MVP 약 2억 원)', 's05b_why_often s12_why_us s15_bm s15a_action s16_unit s17_3y s17b_ltv s19_close', '3개년 BM v5 · 5년 BM 단순판 · IR BM v3 장표값 · MVP 6개월 예산(12-03)', '당사 추정'),
            ('CJ 계열 사업 · 그룹 활용 · 78.4%', 's02a_why_spend s12b_bridge s21a_cj_market', '팀 피드백 대응 근거(2026-12-03) 1·2·4절', '공시 · 누리집 · 업체 자료 · 당사 추정')]
    cw = [3.3, 0.6, 3.37, 1.6]
    hdr = ['숫자', '장', '출처', '근거 강도']
    x = L
    for j, h in enumerate(hdr):
        text(s, x + 0.06, 1.58, cw[j], 0.16, h, 7, True, MUTE); x += cw[j]
    rh = 0.127   # 4장 당사 추정 줄을 더해 25줄(2026-12-03)
    for i, r in enumerate(rows):
        y = 1.76 + i * rh
        if i % 2 == 0: box(s, L, y, W, rh, LIGHT)
        x = L
        for j, t in enumerate(r):
            if j == 1: t = pages(t)
            text(s, x + 0.06, y, cw[j] - 0.08, rh, t, 6.1, j == 0, INK if j == 0 else SUB, anchor=MSO_ANCHOR.MIDDLE); x += cw[j]


def a2_assumptions():
    s = content('부록 · 계산식·예시', '덱에 쓴 계산식과 예시 가정',
                '계산은 공식 값끼리만 했고, 장면의 날짜와 업체 수는 예시입니다',
                'BM 가정(수수료율·매니저 처리 건수·제휴 비중·확보비)은 ' + pages('s15_bm s17b_ltv', '~') + '장과 산출물/charts/ROOMOVE IR BM v3 장표값 2026-12-03(BM v5, 모두 당사 추정)')
    rows = [('28조 원 계산', '(가구·조명 1만 8천 + 가전 3만 4천 + 가전 수리·렌탈 1만 5천 + 가사서비스 1만 + 집 수리 2만 7천) = 월 10만 4천 원 × 12 × 일반가구 2,249.5만 = 약 28.1조 원. 반올림 오차 최대 ±0.7조', '당사 계산'),
            ('4장 점선(당사 추정)', '한 집 1년 = 전국 ÷ 일반가구. 이사 350만 세대 × 업체 이용 90% × 72만 원 + 에어컨 이전 0.2조 = 2.5조(11만 원). 중개보수: 매매 72.6만·전월세 250만~280만 건 × 법정 상한요율 × 양쪽 × 80% = 3.5조(16만 원). 인테리어: 11조(2017) − 집 수리 겹침 절반 3.65조 = 7.4조(33만 원). 합계 41.5조(34~49조), 한 집 184만 원(153만~216만)', '당사 추정'),
            ('28조에서 뺀 것', '이사·중개보수·인테리어 공사(공식 금액 없음), 온라인 가구·가전 거래액(겹침), 건축물 유지·보수 13.8조(비주거 포함 전망치), 월세·관리비(주거비)', '원칙'),
            ('예시 가족', '수도권 아파트 전세 세입자 가족(30대 부부·아이 1명), 아파트 → 아파트. 이삿날 3/14(토) → 3/17로 밀림(전 세입자 퇴거 지연 예시). 맡길 일 6개(인테리어 부분 시공 3/10~12·입주청소·이사·인터넷 설치·에어컨 설치·가구·가전 배송). 이삿날이 밀리면 새집이 비는 날도 밀려 인테리어 시공도 3/13~15로 옮김', '예시'),
            ('‘업체 여섯 곳’ · ‘전화 여섯 통’', '예시 가족의 맡길 일 수 기준. 실제 연락 수는 MVP에서 잰다', '예시'),
            ('순서 기준', '인테리어는 청소 전 · 청소는 짐 들어오기 전 · 인터넷·에어컨은 이사 당일 오후(기사 따로 방문) · 가구·가전 배송은 이사 다음 날 이후', '당사 설계'),
            ('MVP 범위', '수도권 한 권역 10~15가구. 앱이 초안을 만들고 매니저가 업체 확정·변경을 전화로 처리(예외만 사람)', '당사 계획'),
            ('지킬 선', '이사는 허가 업체와 제휴하고 운송플랫폼으로 등록, 이사 계약 확정은 가족이 직접(개정 화물법 2027-09-23 시행, 국토부 질의 예정), 매물 중개는 하지 않음(공인중개사법), 보험은 대리점 제휴, 고객 정보는 팔지 않고 동의 범위 안에서만 연결', '법 검토 필요')]
    for i, (k, d, t) in enumerate(rows):
        y = 1.6 + i * 0.405   # 4장 점선 계산식 줄을 더해 8줄(2026-12-03)
        box(s, L, y, W, 0.375, LIGHT)
        text(s, L + 0.12, y, 1.9, 0.375, k, 8.5, True, INK, anchor=MSO_ANCHOR.MIDDLE)
        text(s, L + 2.05, y, 5.75, 0.375, d, 7, False, SUB, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
        text(s, R - 1.0, y, 0.9, 0.375, t, 7.5, True, ACC, PP_ALIGN.RIGHT, MSO_ANCHOR.MIDDLE)


def a3_check():
    s = content('부록 · 확인 필요', '덱에 쓰기 전 확인하거나 MVP에서 채울 숫자',
                '숫자가 없는 칸은 비워 두고 채우는 방법을 함께 적었습니다',
                '근거: 왜 이사부터 2026-12-03 6절·보강 6~7절, 커머스 대 반복매출 7절, 이사 일정 조율 경쟁사 상세 5절, 솔루션 강조 설계 6절, 반복매출 근거 2026-12-03')
    rows = [('가족이 이사 한 번에 연락한 업체 수', 's07_problem s10_aha s11_house s19_close', '빈칸(예시 ‘여섯 곳’)', '입주 예정자 설문 · MVP 첫 면담'),
            ('일정이 바뀌는 횟수와 그때 드는 돈', 's07_problem s11_house', '빈칸', '설문 · MVP 약속일 대비 실제일'),
            ('25.2%·26.4%·24.9%·20.5% 원문, 당일 추가 비용 평균', 's07_problem s10_aha s11_house', '언론 인용 값 · 빈칸', '소비자원 원문 대조 · MVP 실측'),
            ('무브제 변경 절차·가격, 로그인 뒤 앱 화면(짐싸·무빙패스·홈닉)', 's04_gap s12_why_us', '공개 자료·공개 화면만', '상담 문의 · 가입 후 캡처'),
            ('스캔·새집 가구 배치 구현 범위', 's08_solution s10_aha s11_house s12_why_us', '시연 화면(목업)', '개발 범위 확인 · MVP에서 정확도 실측'),
            ('이사 단위 통계(가구 기준)와 결혼·출산 비교', 's05b_why_often', '사람·건 단위 대략값', '가구 단위 이동 통계 확인'),
            ('이사 앞뒤 지출 국내 금액 · 거래처 전환율', 's05b_why_often', '빈칸(해외 논문·설문만)', '이사 1년 내 경험자 설문'),
            ('고객 정보 제공 의향 · 업체별 동의율', 's12b_bridge', '빈칸', '설문 · MVP 항목별 입력·동의율'),
            ('업체 멤버십 금액 · 업체 지불 의향', 's13_roadmap s15_bm', '빈칸(숨고 참고값)', 'MVP 업체 면담'),
            ('6개월 재문의 · 12개월 재구매 · 2년 차 유지 · 만기 응답률', 's13_roadmap s17b_ltv s18a_hypotheses', '빈칸(가설)', 'MVP 가구 추적'),
            ('맞춤 추천 제휴 수수료율 · 이사 1건당 연결 주문 수', 's13_roadmap s15_bm', '빈칸(공개값 없음)', '판매사 제휴 협상 · MVP'),
            ('BM 흑자 조건(제휴 80%·매니저 80건·수수료 20%/5%·인력 4명)', 's16_unit s17_3y s17b_ltv', '당사 추정(BM v5)', 'MVP 실측 · 업체 인터뷰로 갱신'),
            ('이사 업체 월 구독 · 가족 이용료의 적법성', 's12_why_us s15_bm', '법 정밀 확인: 월 구독은 허용 쪽, 이용료는 회색', '국토부 물류산업과 서면 질의 · 변호사 검토'),
            ('중개사 제휴 대가 · 제조사 앱 연동 조건', 's13_roadmap s20b_cycle', '빈칸', '법률 자문 · 파트너 계약 문의'),
            ('MVP 목표 값(연락 수) · 가설 1·3 통과 기준', 's18a_hypotheses s19_close', '빈칸', '첫 측정 뒤 정함'),
            ('‘못 맡긴다’ 가설 · CJ대한통운 이사 규모 · 그룹 활용 효과', 's02a_why_spend s12b_bridge s21a_cj_market', '빈칸(가설·추정)', '이사 고객 설문 · 계열사 면담')]
    cw = [3.0, 1.15, 2.2, 2.52]
    hdr = ['숫자', '장', '지금', '채우는 방법']
    x = L
    for j, h in enumerate(hdr):
        text(s, x + 0.08, 1.58, cw[j], 0.18, h, 7.5, True, MUTE); x += cw[j]
    for i, r in enumerate(rows):
        y = 1.8 + i * 0.19
        box(s, L, y, W, 0.175, LIGHT)
        x = L
        for j, t in enumerate(r):
            if j == 1: t = pages(t)
            text(s, x + 0.08, y, cw[j] - 0.1, 0.175, t, 6.5, j == 0, INK if j == 0 else (WARN if j == 2 and ('빈칸' in t or '확인 중' in t or '회색' in t) else SUB), anchor=MSO_ANCHOR.MIDDLE); x += cw[j]


# 팀 역할(12-01 코멘트 대조 ⑧, 사용자 2026-12-03 "부록에 1장, 역량 강조 아님"): 누가 무엇을 맡는지만.
# 사람 수·역할은 MVP 6개월 예산(2026-12-03)의 고정 4명(개발·기획·영업)·매니저 1명. 이름·경력은 venture/ 안 자료에 없어 비워 둠(지어내지 않음)
TEAM = [  # (역할, 다음 6개월에 맡는 일, 재는 숫자)
    ('기획', '일정표와 새집 배치도 화면 범위를 정하고, 이사 가구 10명 면담과 입주 예정자 설문을 맡습니다', '가족이 직접 한 업체 연락 수'),
    ('개발', '이삿날 하나로 여섯 업체 일정을 잡고, 바뀌면 다시 맞추는 기능과 스캔 배치 시연을 만듭니다', '스캔·배치 구현 범위'),
    ('영업(업체 제휴)', '업체 15~25곳을 면담해 수수료와 월 구독을 받아들일지 묻고, 중개사·관리회사 제휴로 가족을 모읍니다', '수수료 수용률, 제휴로 오는 비중'),
    ('매니저', '업체에 전화해 날짜를 확정하고, 못 잡으면 대안 업체를 찾고, 당일 문제를 받습니다', '일정 변경 1건 처리 시간'),
    ('담당 정할 일', '계열사 실험 1건(대한통운 배송일을 이삿날에 맞춤), 국토부 서면 질의와 변호사 검토 5문항', '가족 이용료·월 구독 적법성'),
]


def a4_team():
    s = content('부록 · 팀', '누가 무엇을 맡는지',
                '다음 6개월 MVP 기준 역할입니다. 고정 인력 4명(개발, 기획, 영업)과 매니저 1명입니다',
                '사람 수는 MVP 6개월 예산(2026-12-03, 5년 BM 단순판 1년 차 기준, 당사 계획). 사람별 배치, 이름, 관련 경력은 팀이 정한 뒤 채운다')
    cw = [1.45, 4.15, 1.9, 1.37]
    hdr = ['역할', '다음 6개월에 맡는 일', '책임지는 숫자', '이름 · 관련 경력']
    x = L
    for j, h in enumerate(hdr):
        text(s, x + 0.08, 1.58, cw[j], 0.18, h, 8, True, MUTE); x += cw[j]
    rh = 0.48
    for i, (role, job, num) in enumerate(TEAM):
        y = 1.82 + i * (rh + 0.06); last = i == len(TEAM) - 1
        box(s, L, y, cw[0] - 0.05, rh, LIGHT if last else DARK)
        text(s, L + 0.1, y, cw[0] - 0.2, rh, role, 9.5, True, SUB if last else WHITE, anchor=MSO_ANCHOR.MIDDLE)
        box(s, L + cw[0], y, cw[1] + cw[2] - 0.05, rh, LIGHT)
        text(s, L + cw[0] + 0.1, y, cw[1] - 0.2, rh, job, 8, False, INK, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
        text(s, L + cw[0] + cw[1] + 0.05, y, cw[2] - 0.15, rh, num, 7.5, True, ACC, anchor=MSO_ANCHOR.MIDDLE, spacing=1.0)
        x = L + cw[0] + cw[1] + cw[2]
        box(s, x, y, cw[3], rh, None, line=GREY1, dash=True)
        if last: text(s, x, y, cw[3], rh, '팀이 정함', 7, False, MUTE, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)


D = lambda *a: (lambda: divider(*a))


def archive_divider():
    """'보관 장표' 구분 장(검정 바탕). 이 뒤의 장은 본문에서 뺀 것이다(2026-12-03 사용자: 지우지 말고 맨 끝에 구분해 모음)."""
    divider('보관', '보관 장표(본문에서 뺀 것)', '본문에서 뺀 장을 지우지 않고 여기에 모읍니다. 옛 구분 장 다섯은 흐름을 말하는 간지로 바꿔 본문에 다시 넣었습니다')


def archived(f):
    def g():
        f(); archive_tag(prs.slides[-1])
    g.__name__ = f.__name__ if not hasattr(f, 'key') else f.key
    return g


def sec(key, no, title, sub):
    """본문 간지(2026-12-03 사용자 "흐름에 맞게 간지를 넣어서"). v2 구분 장 디자인 그대로, 번호 + 흐름을 말하는 제목 + 앞 구간을 받아 다음을 여는 부제."""
    g = lambda: divider(no, title, sub); g.__name__ = key; g.sec = (no, title, sub)
    return g


SEC01 = sec('sec01', '01', '집에 쓰는 돈과 맞춰지지 않는 업체 일정',
            '집은 손이 더 가고 돈도 많이 쓰지만, 여러 업체의 날짜를 함께 맞춰 주는 곳은 찾지 못했습니다')
SEC02 = sec('sec02', '02', '이삿날 하루에 몰리는 업체 여섯 곳',
            '업체 날짜가 이삿날 하루에 몰리기 때문에, 이사하는 가족 지현네의 문제부터 봅니다')
SEC03 = sec('sec03', '03', '이삿날 하나로 맞추는 여섯 업체 일정',
            '지현네가 혼자 맞추던 여섯 업체 날짜를, 이삿날 하나만 받아 저희가 맞추고 바뀌면 다시 맞춥니다')
SEC04 = sec('sec04', '04', '이사에서 시작해, 사는 동안과 다음 집까지 맡습니다',   # 사용자가 창에서 직접 고침(2026-12-03): 주거 한 바퀴를 다 맡는다는 뜻
            '이사 뒤에는 사는 동안 관리와 가구·가전을, 그다음엔 다음 이사와 다음 집 매물까지. 이사 때 남은 우리 집 배치도와 기록으로 한 단계씩 넓힙니다')
SEC05 = sec('sec05', '05', '돈 버는 방법과 다음 6개월',
            '이렇게 넓히는 동안 누가 돈을 내는지, 그리고 다음 6개월에 어떤 숫자부터 확인할지 말씀드립니다')
# 간지 사이 '왜 다음으로 넘어가는지'(맨 끝 발표 흐름 한 장에 씀)
WHY_NEXT = {'sec01': '업체 날짜가 이삿날 하루에 몰리니 이사부터 봅니다',
            'sec02': '지현네가 혼자 맞추는 여섯 업체 날짜를 저희가 맞춥니다',
            'sec03': '이사 때 남은 배치도와 기록으로 사는 동안과 다음 집까지 넓힙니다',
            'sec04': '넓히는 동안 누가 돈을 내고 무엇부터 확인할지 봅니다',
            'sec05': '맺음 뒤에는 부록과 보관 장표입니다'}


def s99_flow():
    """맨 끝 '발표 흐름 한눈에'(사용자 2026-12-03: 나만 파악하려는 것, 맨 밑에 한 장). 발표에 쓰지 않음.
    간지 구간 다섯을 열로, 열마다 장 번호·헤드라인 한 줄, 열 사이 화살표, 열 아래 '왜 다음으로'."""
    s = content('내부 확인용 · 발표에 쓰지 않음', '발표 흐름 한눈에',
                '간지 다섯 구간과 장마다 헤드라인 한 줄입니다. 화살표 아래 문장이 다음 구간으로 넘어가는 이유입니다',
                f"헤드라인은 각 장 제목 그대로, 장 번호는 이 판 기준(간지 포함 {len(SLIDES)}장). 맺음 뒤 부록 {pages('a1_sources a4_team', '~')}장(출처·가정·확인할 것·출구·시작점 비교·팀 역할), 보관 {NO['archive_divider']}장")
    groups, cur = [], None
    for i, f in enumerate(SLIDES):
        if f is a1_sources: break
        if hasattr(f, 'sec'):
            cur = (f, []); groups.append(cur); continue
        sl = prs.slides[i]
        head = '표지' if f is s01_cover else next((ph.text_frame.text for ph in sl.placeholders if ph.placeholder_format.idx == 0), f.__name__)
        (cur[1] if cur else (groups.append((None, [])) or groups[-1][1])).append((i + 1, head.replace('\n', ' ').replace('\x0b', ' ')))
    if groups[0][0] is None:                      # 표지는 첫 구간 앞에 붙인다
        pre = groups.pop(0)[1]; groups[0][1][:0] = pre
    n = len(groups); gap = 0.2; cw = (W - gap * (n - 1)) / n; y0, ybot = 1.62, 4.3
    for k, (g, items) in enumerate(groups):
        x = L + k * (cw + gap); no, title, sub = g.sec
        box(s, x, y0, cw, 0.5, DARK)
        text(s, x + 0.06, y0 + 0.03, cw - 0.12, 0.16, f'{no} · {NO[g.__name__]}장', 6.5, True, GREY1)
        text(s, x + 0.06, y0 + 0.17, cw - 0.12, 0.32, title, 7.5, True, WHITE, spacing=0.95)
        y = y0 + 0.56
        for pno, head in items:
            lines = max(1, -(-len(head) // 17))
            h = 0.115 * lines + 0.04
            text(s, x, y, 0.2, 0.14, str(pno), 6.5, True, ACC)
            text(s, x + 0.2, y, cw - 0.2, h, head, 6.2, False, INK, spacing=0.95)
            y += h + 0.02
        box(s, x, ybot, cw, 0.36, LAV)
        text(s, x + 0.06, ybot, cw - 0.12, 0.36, '→ ' + WHY_NEXT[g.__name__], 6.5, True, ACC, anchor=MSO_ANCHOR.MIDDLE, spacing=0.95)
        if k < n - 1:
            ar = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x + cw + 0.03), Inches(y0 + 0.15), Inches(gap - 0.06), Inches(0.2))
            ar.fill.solid(); ar.fill.fore_color.rgb = ACC; ar.line.fill.background(); noshadow(ar)



# 2026-12-03 밤 최종 순서(사용자 "장표를 인위적으로 나눌 필요 없다. 유기적인 흐름으로"): 영어 섹션 라벨을 본문에서 빼고,
# 헤드라인과 아래 띠 문장만 이어 읽어도 이야기가 되게 했다. 출구·시작점 비교는 부록.
# 2026-12-03 사용자 "흐름에 맞게 간지를 넣어서 수정해 봐": 이야기 전환점 다섯 곳에 문장형 간지(SEC01~05)를 다시 넣고,
# 보관에 있던 옛 구분 장 다섯(MARKET/PROBLEM…)은 지움. 본문 영어 꼬리표는 그대로 뺌. 맨 끝에 내부용 '발표 흐름 한눈에'.
SLIDES = [s01_cover,
          SEC01, s02a_why_spend, s02_market, s03b_incumbents, s03_shift, s04_gap,   # 시장 → 강자의 구멍 → 연결 플랫폼 → 다시 맞춰 주는 곳 없음
          SEC02, s05b_why_often, s07_problem,                                       # 그래서 이사 → 지현네
          SEC03, s08_solution, s09_before_after, s10_aha, s11_house, s12_why_us,    # 솔루션(그대로) → 왜 우리
          SEC04, s05a_space_change, s12b_bridge,                                    # 다리: 이사 때 만든 것 → 남는 기록
          s13_roadmap, s14_precedents, s14b_bookend, s20b_cycle, s21a_cj_market,    # 확장 청사진
          SEC05, s15_bm, s15a_action, s16_unit, s17_3y, s17b_ltv,                   # BM(v5) + 액션 플랜(5년 단순판)
          s18a_hypotheses, s19_close,                                               # 가설 → 맺음
          a1_sources, a2_assumptions, a3_check, s18_exit, s05_why_entry, a4_team,   # 부록(팀 역할 2026-12-03 추가)
          archive_divider,
          s99_flow]                                                                 # 내부 확인용 발표 흐름 한 장
NO = {f.__name__: i for i, f in enumerate(SLIDES, 1)}


def pages(names, sep='·'):
    """함수 이름(공백 구분)을 실제 장 번호로. sep='~'면 첫 장~끝 장."""
    ns = sorted(NO[n] for n in names.split())
    return f'{ns[0]}~{ns[-1]}' if sep == '~' else '·'.join(map(str, ns))


from ir_deck_v3_notes import NOTES, note_text, write_md
missing = [f.__name__ for f in SLIDES if f.__name__ not in NOTES]
assert not missing, missing
for f in SLIDES:
    before = len(prs.slides); f()
    sl = prs.slides[-1] if len(prs.slides) > before else COVER
    sl.notes_slide.notes_text_frame.text = note_text(NOTES[f.__name__])     # 발표자 노트(2026-12-03)
prs.part.rename_slide_parts([sid.rId for sid in prs.slides._sldIdLst])
prs.save(OUT)
subprocess.run([sys.executable, os.path.join(HERE, 'deck_korean_wrap.py'), OUT], check=True)
write_md(os.path.join(OUTDIR, 'ROOMOVE IR 덱 v3 발표 노트 2026-12-03.md'), [(NO[f.__name__], NOTES[f.__name__]) for f in SLIDES])
print('saved', OUT, len(prs.slides))
