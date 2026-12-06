"""ROOMOVE 제품 라인업 장(무료~유료 단계, BM 연결)을 열린 덱 28장 자리에 넣는다 (2026-12-06)."""
import sys, os, time, win32com.client, pywintypes
sys.stdout.reconfigure(encoding='utf-8')

DECK = os.path.abspath('산출물/ROOMOVE 팀 장표 2026-12-06 구글 1513.pptx')
POS = 28  # 27장(PRODUCT 비교) 다음, 이사 BM 장 앞


def rgb(h):  # 'RRGGBB' → PowerPoint BGR int
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return r + g * 256 + b * 65536


INK, SUB, FAINT, CARD, LINE, BLUE, LAV = '111113', '6B6B70', '9A9AA1', 'F3F3F5', 'D4D4D8', '3D38F5', 'E9E8FF'
FONT = 'Malgun Gothic'


def retry(fn, n=30):
    for i in range(n):
        try:
            return fn()
        except pywintypes.com_error as e:
            if e.hresult in (-2147418111, -2147417846) and i < n - 1:
                time.sleep(0.5)
                continue
            raise


pres = retry(lambda: win32com.client.GetObject(DECK))
for sl in list(pres.Slides):
    if sl.Tags('NUMSLIDE') == 'lineup':
        if '--rebuild' in sys.argv:   # 이 스크립트가 만든 장만 다시 만듦
            print('지난 시도 장 지움:', sl.SlideIndex); sl.Delete()
        else:
            raise SystemExit(f'이미 있음: {sl.SlideIndex}장')

bm = pres.Slides(POS)
assert bm.Shapes('BM27_t3') is not None
layout = bm.CustomLayout
s = pres.Slides.AddSlide(POS, layout)
s.Tags.Add('NUMSLIDE', 'lineup')
sh = s.Shapes


def box(x, y, w, h, fill=None, shape=1, line=None, adj=None, name=None):
    r = sh.AddShape(shape, x, y, w, h)
    if fill:
        r.Fill.Visible = -1; r.Fill.Solid(); r.Fill.ForeColor.RGB = rgb(fill)
    else:
        r.Fill.Visible = 0
    if line:
        r.Line.Visible = -1; r.Line.ForeColor.RGB = rgb(line[0]); r.Line.Weight = line[1]
    else:
        r.Line.Visible = 0
    if adj is not None:
        r.Adjustments._oleobj_.Invoke(0, 0, 4, 0, 1, adj)  # Item(1) = adj
    r.Shadow.Visible = 0
    if name:
        r.Name = name
    return r


def text(x, y, w, h, runs, align=1, anchor=1, name=None, tagkey=None, skip=False, spacing=1.0):
    """runs: [(문단 글, 크기, 굵게, 색)] — 문단마다 서식."""
    t = sh.AddTextbox(1, x, y, w, h)
    tf = t.TextFrame
    tf.WordWrap = -1; tf.AutoSize = 0
    tf.MarginLeft = tf.MarginRight = 0; tf.MarginTop = tf.MarginBottom = 0
    tf.VerticalAnchor = anchor
    tr = tf.TextRange
    tr.Text = '\r'.join(r[0] for r in runs)
    for i, (txt, size, bold, color) in enumerate(runs, 1):
        p = tr.Paragraphs(i)
        p.Font.Name = FONT; p.Font.NameFarEast = FONT
        p.Font.Size = size; p.Font.Bold = -1 if bold else 0; p.Font.Color.RGB = rgb(color)
        p.ParagraphFormat.Alignment = align
        p.ParagraphFormat.SpaceWithin = spacing
        p.LanguageID = 1042
    t.Height = h
    if name:
        t.Name = name
    if tagkey:
        t.Tags.Add('NUM', tagkey)
    if skip:
        t.Tags.Add('NUMSKIP', '1')
    return t


# ---- 자리표시자(라벨·제목·부제·자료) ----
ph = {}
for p in s.Shapes:
    if p.Type == 14:
        ph[round(p.Top)] = p
src = {round(p.Top): p for p in bm.Shapes if p.Type == 14}
TXT = {
    28: 'PRODUCT LINEUP',
    48: '스캔은 무료이고, 돈은 업체와 맡기는 고객이 냅니다',
    86: '스캔만 해 보는 분은 끝까지 무료이고, 매출은 업체를 연결할 때부터 생깁니다',
    357: '자료: 당사 추정(BM v5 한눈에 보기). 매니저 이용료 결제 비율·케어 우리 몫은 근거 없는 팀 가정으로 MVP에서 확인',
}
for top, p in sorted(ph.items()):
    key = min(TXT, key=lambda k: abs(k - top))
    p.TextFrame.TextRange.Text = TXT[key]
    sp = src[min(src, key=lambda k: abs(k - top))]
    sp.TextFrame.TextRange.Characters(1, 1).Font  # 서식 참고용
    f, g = p.TextFrame.TextRange.Font, sp.TextFrame.TextRange.Font
    f.Name, f.NameFarEast, f.Size, f.Bold, f.Color.RGB = g.Name, g.NameFarEast, g.Size, g.Bold, g.Color.RGB
    p.TextFrame.TextRange.LanguageID = 1042
    for a in ('Left', 'Top', 'Width', 'Height'):
        setattr(p, a, getattr(sp, a))
    for a in ('MarginLeft', 'MarginRight', 'MarginTop', 'MarginBottom', 'VerticalAnchor', 'WordWrap'):
        setattr(p.TextFrame, a, getattr(sp.TextFrame, a))
    p.TextFrame.TextRange.ParagraphFormat.Alignment = sp.TextFrame.TextRange.ParagraphFormat.Alignment
    p.TextFrame2.TextRange.ParagraphFormat.LeftIndent = 0
    p.TextFrame2.TextRange.ParagraphFormat.FirstLineIndent = 0
    p.Name = {28: 'LU_label', 48: 'LU_title', 86: 'LU_sub', 357: 'LU_source'}[key]
s.Shapes('LU_label').TextFrame2.TextRange.Font.Spacing = bm.Shapes('Google Shape;1416;p144').TextFrame2.TextRange.Font.Spacing

# ---- 위: 단계 4칸(제품 화면) ----
X0, LABW = 40, 58
COLX0, GAP = X0 + LABW + 8, 8
COLW = (680 - COLX0 - 3 * GAP) / 4
cols = [COLX0 + i * (COLW + GAP) for i in range(4)]
CT, CH = 114, 72   # 그림 칸 위치·높이

names = ['AI 배치 컨설팅', '맞춤 상품/업체 제안', '이사 매니지먼트', '케어 구독·가구 구매']
pics = [(20, 'Google Shape;1346;p137'), (22, 'Google Shape;1378;p139'), (24, 'Google Shape;1399;p141')]

for i, x in enumerate(cols):
    box(x, CT, COLW, CH, fill=LAV, shape=5, adj=0.08, name=f'LU_card{i+1}')

for i, (sn, nm) in enumerate(pics):
    srcp = pres.Slides(sn).Shapes(nm)
    retry(lambda: srcp.Copy())
    time.sleep(0.3)
    pr = retry(lambda: s.Shapes.Paste())
    p = pr.Item(1)
    p.LockAspectRatio = -1
    # 위쪽 화면만 보이게 아래를 자름(원본 높이의 46%만 남김)
    p.ScaleHeight(1, -1); p.ScaleWidth(1, -1)
    p.PictureFormat.CropBottom = p.PictureFormat.CropBottom + p.Height * 0.54
    vis = CH - 10
    p.Height = vis
    p.Left = cols[i] + (COLW - p.Width) / 2
    p.Top = CT + CH - vis
    p.Name = f'LU_pic{i+1}'

# 4번째: 케어 — 단순 아이콘(파란 원 + 흰 집)
cx, cy, R = cols[3] + COLW / 2, CT + CH / 2, 25
box(cx - R, cy - R, 2 * R, 2 * R, fill=BLUE, shape=9, name='LU_icon_circle')
box(cx - 14, cy - 15, 28, 13, fill='FFFFFF', shape=7, name='LU_icon_roof')
box(cx - 10, cy - 2, 20, 15, fill='FFFFFF', shape=1, name='LU_icon_body')
box(cx - 3, cy + 5, 6, 8, fill=BLUE, shape=1, name='LU_icon_door')

# 이름(번호 원 + 제품 이름)
NY = CT + CH + 7
for i, x in enumerate(cols):
    c = box(x, NY + 1, 16, 16, fill=BLUE, shape=9, name=f'LU_no{i+1}')
    tr = c.TextFrame.TextRange
    tr.Text = f'0{i+1}'
    tr.Font.Name = FONT; tr.Font.Size = 7; tr.Font.Bold = -1; tr.Font.Color.RGB = rgb('FFFFFF')
    c.TextFrame.MarginLeft = c.TextFrame.MarginRight = c.TextFrame.MarginTop = c.TextFrame.MarginBottom = 0
    c.TextFrame.WordWrap = 0
    c.Tags.Add('NUMSKIP', '1')
    text(x + 21, NY, COLW - 21, 18, [(names[i], 12, True, INK)], anchor=3, name=f'LU_name{i+1}')

# 왼쪽 위: 이용 방향
text(X0, CT + 24, LABW, 36, [('가볍게 써 보기', 9, False, FAINT), ('↓', 9, False, FAINT), ('맡기기', 9, True, INK)],
     name='LU_flow') if False else None
text(X0, CT + CH - 30, LABW + 4, 30, [('오른쪽일수록', 8, False, SUB), ('더 많이 맡김 →', 8, True, INK)], name='LU_flow')

# 굵은 구분선
DY = NY + 23
ln = sh.AddLine(X0, DY, 680, DY)
ln.Line.ForeColor.RGB = rgb(INK); ln.Line.Weight = 2.25; ln.Name = 'LU_divider'

# ---- 아래 표 ----
rows = [
    ('누가 쓰나', 25),
    ('해 주는 일', 25),
    ('고객 가격', 19),
    ('우리 수익원', 25),
    ('시작', 11),
]
cells = [
    # 누가 쓰나
    [[('새집을 스캔해 보는 사람', 10, True, INK), ('이사가 안 정해져도 됨', 8.5, False, SUB)],
     [('이사 날짜가 정해진 가족', 10, True, INK)],
     [('날짜 맞추기까지 맡기고', 10, True, INK), ('싶은 맞벌이 가족', 10, True, INK)],
     [('입주한 가족', 10, True, INK)]],
    # 해 주는 일
    [[('두 집 스캔, 새집에', 9.5, False, INK), ('가구 미리 놓아 보기', 9.5, False, INK)],
     [('입주청소·시공·에어컨 업체', 9.5, False, INK), ('추천과 예약, 이삿날 일정표', 9.5, False, INK)],
     [('날짜가 바뀌면 업체마다', 9.5, False, INK), ('일정을 다시 맞춰 줌', 9.5, False, INK)],
     [('에어컨 청소·필터·하자 보수를', 9.5, False, INK), ('때 되면 챙김, 가구·가전 구매', 9.5, False, INK)]],
    # 고객 가격
    [[('무료', 14, True, BLUE)], [('무료', 14, True, BLUE)],
     ('{cs_price|man0}만 원(선택)', 'lu_csprice', [('9만 원(선택)', 14, True, INK)]),
     ('케어 월 {care_price|man0}만 원', 'lu_careprice', [('케어 월 2만 원', 14, True, INK)])],
    # 우리 수익원
    [[('없음', 10, True, FAINT), ('그 집 배치도가 남음', 8.5, False, SUB)],
     ('업체 연결 수수료\r이사 1건 {move_fee|man1}만 원', 'lu_movefee',
      [('업체 연결 수수료', 10, True, INK), ('이사 1건 11.2만 원', 10, True, BLUE)]),
     ('매니저 이용료\r{cs_payrate|inv}명 중 1명 결제 가정', 'lu_cspay',
      [('매니저 이용료', 10, True, INK), ('5명 중 1명 결제 가정', 8.5, False, SUB)]),
     ('케어 요금의 {care_share|pct0}%\r가구·가전 구매의 {com_rate|pct0}%', 'lu_careshare',
      [('케어 요금의 20%', 10, True, INK), ('가구·가전 구매의 10%', 10, True, INK)])],
    # 시작
    [[('1년 차', 9, False, SUB)], [('1년 차', 9, False, SUB)], [('1년 차', 9, False, SUB)],
     [('2년 차부터', 9, True, BLUE)]],
]

y = DY + 5
for r, (lab, h) in enumerate(rows):
    text(X0, y, LABW, h, [(lab, 9, True, SUB)], anchor=1, name=f'LU_row{r+1}')
    for c, x in enumerate(cols):
        cell = cells[r][c]
        nm = f'LU_r{r+1}c{c+1}'
        if isinstance(cell, tuple):
            tpl, key, runs = cell
            text(x, y, COLW, h, runs, name=nm, tagkey=key)
        else:
            text(x, y, COLW, h, cell, name=nm)
    y += h
    if r < len(rows) - 1:
        l2 = sh.AddLine(X0, y + 2.5, 680, y + 2.5)
        l2.Line.ForeColor.RGB = rgb(LINE); l2.Line.Weight = 0.75; l2.Name = f'LU_rule{r+1}'
        y += 5

print('넣음:', s.SlideIndex, '장, SlideID', s.SlideID, ', 표 끝 y', round(y, 1))
