# 기록 선순환 장(이사 축 하나에 스캔·예약·매니저, → 가구·가전 구매 → 케어 구독 → 다시 이사)
# 양식: ROOMOVE 최종 파일 15장 BUSINESS MODEL(회색 배경, CJ ONLYONE, 남색·주황, 점선 카드=확장 단계)
# 사용: python build_slide_record_cycle.py final|work [png경로]
#   final: 열린 'ROOMOVE 최종' 덱 15장(BUSINESS MODEL, SlideID 270) 뒤
#   work : 열린 '구글 1513' 덱 기록 연결 도식(SlideID 333) 뒤
# 다시 돌리면 이전에 만든 장(RC_src 도형이 있는 장)을 지우고 새로 만든다.
import win32com.client as w, sys, time
I = 72.0
FONT = 'CJ ONLYONE'
NAVY = '042455'; SLATE = '627693'; ORANGE = 'FE5900'
BG = 'F0F0F0'; WHITE = 'FFFFFF'; DASHFILL = 'F9F9F9'; DASHLINE = 'CCCCCC'
GRAY = '888888'; RULE = 'E6E6E6'; BLACK = '000000'

def rgb(h):
    h = h.lstrip('#'); return int(h[4:6], 16) << 16 | int(h[2:4], 16) << 8 | int(h[0:2], 16)

mode = sys.argv[1]
png = sys.argv[2] if len(sys.argv) > 2 else None
app = w.GetActiveObject('PowerPoint.Application')
pres = {x.Name: x for x in app.Presentations}
fin = next(x for n, x in pres.items() if 'ROOMOVE 최종' in n)
if mode == 'final':
    p = fin; anchor_id = 270
else:
    p = next(x for n, x in pres.items() if '구글 1513' in n); anchor_id = 333

for i in range(p.Slides.Count, 0, -1):
    sl = p.Slides(i)
    if any(sh.Name == 'RC_src' for sh in sl.Shapes): sl.Delete()
anchor = p.Slides.FindBySlideID(anchor_id)
s = p.Slides.AddSlide(anchor.SlideIndex + 1, anchor.CustomLayout)
for i in range(s.Shapes.Count, 0, -1): s.Shapes(i).Delete()
s.FollowMasterBackground = 0
s.Background.Fill.Solid(); s.Background.Fill.ForeColor.RGB = rgb(BG)
if mode != 'final': s.DisplayMasterShapes = 0  # 작업본 레이아웃의 아래 ROOMOVE 글자 숨김(로고는 오른쪽 위)

def box(name, x, y, wd, h, fill=None, line=None, dash=False, shape=1, lw=1.0, radius=None):
    sh = s.Shapes.AddShape(shape, x*I, y*I, wd*I, h*I); sh.Name = name
    if fill: sh.Fill.Visible = True; sh.Fill.Solid(); sh.Fill.ForeColor.RGB = rgb(fill)
    else: sh.Fill.Visible = False
    if line:
        sh.Line.Visible = True; sh.Line.ForeColor.RGB = rgb(line); sh.Line.Weight = lw
        if dash: sh.Line.DashStyle = 4
    else: sh.Line.Visible = False
    sh.Shadow.Visible = False
    if radius is not None: sh.Adjustments.SetItem(1, radius)
    return sh

def txt(name, x, y, wd, h, t, size, bold=False, color=BLACK, align=1, anchor=1, target=None, wrap=False):
    sh = target or s.Shapes.AddTextbox(1, x*I, y*I, wd*I, h*I)
    sh.Name = name
    tf = sh.TextFrame; tf.WordWrap = wrap; tf.AutoSize = 0
    tf.MarginLeft = tf.MarginRight = tf.MarginTop = tf.MarginBottom = 0
    tf.VerticalAnchor = anchor
    tr = tf.TextRange; tr.Text = t
    tr.Font.Name = FONT; tr.Font.NameFarEast = FONT; tr.Font.Size = size; tr.Font.Bold = bold
    tr.Font.Color.RGB = rgb(color)
    tr.ParagraphFormat.Alignment = align; tr.ParagraphFormat.SpaceWithin = 1.0
    sh.TextFrame2.TextRange.LanguageID = 1042
    if target is None: sh.Width = wd*I; sh.Height = h*I; sh.Left = x*I; sh.Top = y*I
    return sh

def seg(name, x1, y1, x2, y2, color=NAVY, arrow=False, wt=2.5):
    l = s.Shapes.AddLine(x1*I, y1*I, x2*I, y2*I); l.Name = name
    l.Line.ForeColor.RGB = rgb(color); l.Line.Weight = wt
    if arrow: l.Line.EndArrowheadStyle = 2; l.Line.EndArrowheadLength = 2; l.Line.EndArrowheadWidth = 2
    return l

def chip(name, cx, cy, wd, t, color=NAVY):
    c = box(name, cx - wd/2, cy - 0.15, wd, 0.3, fill=WHITE, line=color, lw=1.25, shape=5, radius=0.5)
    txt(name, 0, 0, 0, 0, t, 9.5, True, color, align=2, anchor=3, target=c)
    return c

def numdot(name, x, y, n):
    c = box(name, x, y, 0.29, 0.29, fill=ORANGE, shape=9)
    txt(name, 0, 0, 0, 0, str(n), 11.4, True, WHITE, align=2, anchor=3, target=c)

def card(key, x, y, wd, h, n, title, desc, dashed):
    box(f'RC_{key}_card', x, y, wd, h, fill=DASHFILL if dashed else WHITE,
        line=DASHLINE if dashed else None, dash=dashed, lw=1.42, shape=5, radius=0.06)
    numdot(f'RC_{key}_no', x+0.2, y+0.17, n)
    txt(f'RC_{key}_title', x+0.6, y+0.14, 2.2, 0.34, title, 17.1, True, BLACK, anchor=3)
    if desc: txt(f'RC_{key}_desc', x+wd-2.0, y+0.17, 1.8, 0.3, desc, 10.7, False, GRAY, align=3, anchor=3)

def does(key, x, y, wd, items, cols=1, colw=None):
    # '하는 일' 회색 라벨 + 주황 굵은 글(받은 기록으로 하는 일)
    seg(f'RC_{key}_rule', x, y-0.1, x+wd, y-0.1, color=RULE, wt=1.5)
    txt(f'RC_{key}_dolbl', x, y, 0.6, 0.27, '하는 일', 10.7, False, GRAY, anchor=3)
    colw = colw or (wd-0.65)
    for k, t in enumerate(items):
        r, c = divmod(k, cols)
        txt(f'RC_{key}_do{k+1}', x+0.65+c*colw, y+r*0.34, colw, 0.27, t, 12.5, True, ORANGE, anchor=3)

# 머리: 라벨 + 로고(최종 파일 15장 로고 그림 복사)
txt('RC_label', 0.42, 0.42, 2.5, 0.2, 'BUSINESS MODEL', 11.4, True, BLACK, anchor=3)
logo = next(sh for sh in fin.Slides.FindBySlideID(270).Shapes if sh.Type == 13 and sh.Left > 500)
logo.Copy(); time.sleep(0.4)
lg = s.Shapes.Paste()(1); lg.Name = 'RC_logo'; lg.Left = logo.Left; lg.Top = logo.Top

# ① 이사 (실선 카드) — 하위 스캔·예약·매니저
X1, Y1, W1, H1 = 0.42, 0.9, 3.9, 1.85
card('m', X1, Y1, W1, H1, 1, '이사', '1년 차', False)
subs = [('스캔', '새집 배치 보기'), ('예약', '업체 추천과 예약'), ('매니저', '이사 매니저')]
SW = (W1 - 0.4 - 0.16) / 3
for k, (a, b) in enumerate(subs):
    sx = X1 + 0.2 + k*(SW + 0.08)
    sb = box(f'RC_m_sub{k+1}', sx, Y1+0.6, SW, 0.62, fill=BG, shape=5, radius=0.12)
    txt(f'RC_m_sub{k+1}_n', sx, Y1+0.67, SW, 0.26, a, 13, True, BLACK, align=2, anchor=3)
    txt(f'RC_m_sub{k+1}_d', sx, Y1+0.94, SW, 0.2, b, 9, False, GRAY, align=2, anchor=3)
does('m', X1+0.2, Y1+1.43, W1-0.4, ['업체 배정과 견적이 더 정확해짐'])

# ② 가구·가전 구매 (점선 카드 = 확장 단계)
X2, Y2, W2, H2 = 5.68, 0.9, 3.9, 1.85
card('c', X2, Y2, W2, H2, 2, '가구·가전 구매', '2년 차부터', True)
txt('RC_c_line', X2+0.2, Y2+0.72, W2-0.4, 0.3, '새집 배치에 맞춰 바로 구매', 12, False, '555555', anchor=3)
does('c', X2+0.2, Y2+1.43, W2-0.4, ['맞는 가구 추천'])

# ③ 케어 구독 (점선 카드)
X3, Y3, W3, H3 = 2.55, 3.55, 4.9, 1.45
card('k', X3, Y3, W3, H3, 3, '케어 구독', '2년 차부터', True)
does('k', X3+0.2, Y3+0.68, W3-0.4, ['세척·필터 알림', '보증 끝나기 전 점검', '기사에게 집 구조 공유', '잘한 업체 재배정'], cols=2, colw=2.0)

# 화살표와 넘겨주는 기록 칩
# A ①→②
seg('RC_A', X1+W1+0.05, 1.82, X2-0.05, 1.82, arrow=True)
chip('RC_A_chip', (X1+W1+X2)/2-0.04, 1.82, 0.98, '평면·배치도')
# B ②→③ (아래로 내려와 왼쪽으로)
BX = 8.55; BY = 4.28
seg('RC_B1', BX, Y2+H2+0.05, BX, BY)
seg('RC_B2', BX, BY, X3+W3+0.05, BY, arrow=True)
chip('RC_B_chip', BX, 3.25, 1.32, '가전 모델·설치일')
# C ①→③ (기록 세 개를 한 번에)
CX = 3.62
seg('RC_C', CX, Y1+H1+0.05, CX, Y3-0.05, arrow=True)
cw = [0.98, 1.2, 1.2]; cy = 3.13
tot = sum(cw) + 0.1*2; cx0 = CX - cw[0] - 0.1 - cw[1]/2
xs = cx0
for k, (wd, t) in enumerate(zip(cw, ['평면·배치도', '시공 부위·날짜', '업체 약속·일정'])):
    chip(f'RC_C_chip{k+1}', xs + wd/2, cy, wd, t); xs += wd + 0.1
# D ③→① 되돌아오는 고리(주황)
DX = 1.3
seg('RC_D1', X3-0.05, BY, DX, BY, color=ORANGE)
seg('RC_D2', DX, BY, DX, Y1+H1+0.05, color=ORANGE, arrow=True)
chip('RC_D_chip', DX, 3.78, 1.72, '방문·관리 이력, 업체 평가', color=ORANGE)

txt('RC_src', 0.42, 5.17, 9.16, 0.16,
    '자료: 제품 라인업 기준 시나리오. 화살표 위 칩은 다음 단계로 넘겨주는 기록, 주황 글은 그 기록으로 하는 일. 실제 사용은 MVP 뒤 확인',
    8.55, False, GRAY, anchor=3)

p.Save()
print('slide', s.SlideIndex, 'id', s.SlideID, 'count', p.Slides.Count, p.FullName)
if png: s.Export(png, 'PNG', 2000, 1125)
