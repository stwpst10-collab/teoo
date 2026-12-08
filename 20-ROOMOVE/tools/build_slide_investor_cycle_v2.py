# 투자자 설득 순환 C장(B장 바로 뒤) — 2026-12-09 사용자 피드백 반영판
#  (1) 기록 칩·화살표 모두 남색(되돌아가는 고리는 점선으로만 구분) (2) '버는 돈' 삭제 → 고객에게 해 주는 일 한 줄
#  (3) 아래 정리 박스 삭제 → 한 집 시간축(입주 전·입주·사는 동안)에 결제 세 번이 찍히는 그림, 가운데 띠는 칩과 화살표만
# 아래는 B장 설명(구조는 같음)
# 논리: 이사 한 번으로 고객을 만남 → 사는 동안 구매·케어로 반복 매출 → 쌓인 기록이 다음 매출을 더 싸고 정확하게
#  - 17장 3단 순환(① 이사 → ② 가구·가전 구매 → ③ 케어 구독 → ①, ①→③ 직접) 유지
#  - 카드마다 버는 돈(16장 BUSINESS MODEL 표현), 화살표마다 넘기는 한 집의 기록
#  - 가운데: 여러 집의 기록이 쌓일수록(간결 플라이휠 요약)
#  - 아래: 투자자 관점 세 줄. 숫자는 BM 엑셀 값만(5년 차 매출, 이사 밖 비중) — 작업본에서는 sync 태그(NUM)를 닮
# 양식: ROOMOVE 최종 파일(회색 배경, CJ ONLYONE, 남색·주황, BUSINESS MODEL 라벨, 로고, 점선 카드=확장 단계)
# 사용: python build_slide_investor_cycle.py final|work [png경로]
#   둘 다 B장(IC_src 도형이 있는 장) 바로 뒤. 다시 돌리면 IC2_src 장을 지우고 새로 만든다.
import win32com.client as w, sys, time, os, re, json
I = 72.0
FONT = 'CJ ONLYONE'
NAVY = '042455'; SLATE = '627693'; ORANGE = 'FE5900'
BG = 'F0F0F0'; WHITE = 'FFFFFF'; DASHFILL = 'F9F9F9'; DASHLINE = 'CCCCCC'
GRAY = '888888'; RULE = 'E6E6E6'; BLACK = '000000'; DARK = '555555'

def rgb(h):
    h = h.lstrip('#'); return int(h[4:6], 16) << 16 | int(h[2:4], 16) << 8 | int(h[0:2], 16)

mode = sys.argv[1]
png = sys.argv[2] if len(sys.argv) > 2 else None
app = w.GetActiveObject('PowerPoint.Application')
key = 'ROOMOVE 최종' if mode == 'final' else '구글 1513'
p = next(x for x in app.Presentations if key in x.Name)


def has(sl, name): return any(sh.Name == name for sh in sl.Shapes)
for i in range(p.Slides.Count, 0, -1):
    if has(p.Slides(i), 'IC2_src'): p.Slides(i).Delete()
anchor = next(p.Slides(i) for i in range(1, p.Slides.Count + 1) if has(p.Slides(i), 'IC_src'))
s = p.Slides.AddSlide(anchor.SlideIndex + 1, anchor.CustomLayout)
for i in range(s.Shapes.Count, 0, -1): s.Shapes(i).Delete()
s.FollowMasterBackground = 0
s.Background.Fill.Solid(); s.Background.Fill.ForeColor.RGB = rgb(BG)
s.DisplayMasterShapes = anchor.DisplayMasterShapes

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

def seg(name, x1, y1, x2, y2, color=NAVY, arrow=False, wt=2.25):
    l = s.Shapes.AddLine(x1*I, y1*I, x2*I, y2*I); l.Name = name
    l.Line.ForeColor.RGB = rgb(color); l.Line.Weight = wt
    if arrow: l.Line.EndArrowheadStyle = 2; l.Line.EndArrowheadLength = 2; l.Line.EndArrowheadWidth = 2
    return l

def chip(name, cx, cy, wd, t, color=NAVY, h=0.3):
    c = box(name, cx - wd/2, cy - h/2, wd, h, fill=WHITE, line=color, lw=1.25, shape=5, radius=0.5)
    txt(name, 0, 0, 0, 0, t, 10, True, color, align=2, anchor=3, target=c)
    return c

def numdot(name, x, y, n, d=0.29, size=11.4):
    c = box(name, x, y, d, d, fill=ORANGE, shape=9)
    txt(name, 0, 0, 0, 0, str(n), size, True, WHITE, align=2, anchor=3, target=c)

def card(k, x, y, wd, h, n, title, when, dashed):
    box(f'IC2_{k}_card', x, y, wd, h, fill=DASHFILL if dashed else WHITE,
        line=DASHLINE if dashed else None, dash=dashed, lw=1.42, shape=5, radius=0.06)
    numdot(f'IC2_{k}_no', x+0.18, y+0.15, n)
    txt(f'IC2_{k}_title', x+0.56, y+0.12, 2.3, 0.34, title, 16, True, BLACK, anchor=3)
    txt(f'IC2_{k}_when', x+wd-1.3, y+0.15, 1.12, 0.29, when, 10.5, False, GRAY, align=3, anchor=3)

def money(k, x, y, wd, t):
    seg(f'IC2_{k}_rule', x, y-0.08, x+wd, y-0.08, color=RULE, wt=1.5)
    txt(f'IC2_{k}_mlbl', x, y, 0.62, 0.28, '버는 돈', 10.5, False, GRAY, anchor=3)
    txt(f'IC2_{k}_money', x+0.68, y, wd-0.68, 0.28, t, 12.5, True, ORANGE, anchor=3)

# 머리: 라벨 + 로고
txt('IC2_label', 0.42, 0.42, 2.5, 0.2, 'BUSINESS MODEL', 11.4, True, BLACK, anchor=3)
logo = next(sh for sh in anchor.Shapes if sh.Name == 'IC_logo')
logo.Copy(); time.sleep(0.4)
lg = s.Shapes.Paste()(1); lg.Name = 'IC2_logo'; lg.Left = logo.Left; lg.Top = logo.Top

def does(k, x, y, wd, t):
    seg(f'IC2_{k}_rule', x, y-0.08, x+wd, y-0.08, color=RULE, wt=1.5)
    txt(f'IC2_{k}_does', x, y, wd, 0.28, t, 12.5, True, NAVY, anchor=3)

# ① 이사 (실선)
X1, Y1, W1, H1 = 0.42, 0.8, 3.9, 1.3
card('m', X1, Y1, W1, H1, 1, '이사', '1년 차', False)
SW = (W1 - 0.36 - 0.16) / 3
for k, a in enumerate(['스캔', '예약', '매니저']):
    sx = X1 + 0.18 + k*(SW + 0.08)
    sb = box(f'IC2_m_sub{k+1}', sx, Y1+0.5, SW, 0.3, fill=BG, shape=5, radius=0.2)
    txt(f'IC2_m_sub{k+1}', 0, 0, 0, 0, a, 11.5, True, BLACK, align=2, anchor=3, target=sb)
does('m', X1+0.18, Y1+0.95, W1-0.36, '날짜가 바뀌어도 업체 일정을 다시 맞춤')

# ② 가구·가전 구매 (점선)
X2, Y2, W2, H2 = 5.68, 0.8, 3.9, 1.3
card('c', X2, Y2, W2, H2, 2, '가구·가전 구매', '2년 차부터', True)
txt('IC2_c_line', X2+0.18, Y2+0.53, W2-0.36, 0.3, '배치도에 맞는 가구·가전 추천', 11.5, False, DARK, anchor=3)
does('c', X2+0.18, Y2+0.95, W2-0.36, '새집 배치에 맞춰 바로 구매')

# ③ 케어 구독 (점선)
X3, Y3, W3, H3 = 1.65, 3.22, 6.7, 0.62
card('k', X3, Y3, W3, H3, 3, '케어 구독', '2년 차부터', True)
txt('IC2_k_does', X3+1.95, Y3+0.12, 3.4, 0.34, '에어컨 청소, 필터, 하자 보수를 때 되면', 12.5, True, NAVY, anchor=3)

# 화살표 + 넘기는 한 집의 기록 (모두 남색, 되돌아가는 고리만 점선)
AX = (X1+W1+X2)/2; AY = Y1 + H1/2
seg('IC2_A', X1+W1+0.04, AY, X2-0.04, AY, arrow=True)
for k, (t, wd) in enumerate([('평면·배치도', 1.12), ('방별 치수', 0.95), ('이삿날', 0.75)]):
    chip(f'IC2_A_chip{k+1}', AX, AY + (k-1)*0.37, wd, t)
CX = 2.45
seg('IC2_C', CX, Y1+H1+0.04, CX, Y3-0.04, arrow=True)
chip('IC2_C_chip1', CX, 2.5, 1.38, '입주일·하자 기록')
chip('IC2_C_chip2', CX, 2.87, 0.95, '시공 부위')
BX = 7.55
seg('IC2_B', BX, Y2+H2+0.04, BX, Y3-0.04, arrow=True)
chip('IC2_B_chip1', BX, 2.5, 1.42, '가전 모델·설치일')
chip('IC2_B_chip2', BX, 2.87, 0.95, '보증 기간')
DX = 0.95; DY = Y3 + H3/2
d1 = seg('IC2_D1', X3-0.04, DY, DX, DY); d1.Line.DashStyle = 4
d2 = seg('IC2_D2', DX, DY, DX, Y1+H1+0.04, arrow=True); d2.Line.DashStyle = 4
chip('IC2_D_chip', DX, 2.62, 0.98, '방문 이력\n업체 평가', h=0.5)

# 가운데 띠: 여러 집의 기록 → 추천 적중↑ 배정 정확↑ → 획득비↓ 재구매↑ (칩과 화살표만)
HX, HY, HW, HH = 3.2, 2.2, 3.6, 0.86
box('IC2_hub', HX, HY, HW, HH, fill=NAVY, shape=5, radius=0.18)
txt('IC2_hub_t', HX, HY+0.08, HW, 0.26, '여러 집의 기록이 쌓일수록', 11.5, True, WHITE, align=2, anchor=3)
def hchip(name, cx, wd, t, fill, color):
    c = box(name, cx - wd/2, HY+0.44, wd, 0.3, fill=fill, shape=5, radius=0.5)
    txt(name, 0, 0, 0, 0, t, 10, True, color, align=2, anchor=3, target=c)
x0 = HX + 0.12
hchip('IC2_h1', x0+0.4, 0.8, '추천 적중 ↑', WHITE, NAVY)
hchip('IC2_h2', x0+1.25, 0.8, '배정 정확 ↑', WHITE, NAVY)
seg('IC2_h_ar', x0+1.71, HY+0.59, x0+1.98, HY+0.59, color=WHITE, arrow=True, wt=2.0)
hchip('IC2_h3', x0+2.38, 0.68, '획득비 ↓', ORANGE, WHITE)
hchip('IC2_h4', x0+3.1, 0.68, '재구매 ↑', ORANGE, WHITE)

# 아래: 한 집 시간축 — 결제가 세 번 찍힘
LY = 4.66
# 집 그림(지붕 + 몸체)
roof = box('IC2_house_roof', 0.5, LY-0.42, 0.5, 0.24, fill=NAVY, shape=7)
body = box('IC2_house_body', 0.57, LY-0.19, 0.36, 0.3, fill=NAVY)
txt('IC2_house_t', 0.42, LY+0.2, 0.66, 0.22, '한 집', 10, True, NAVY, align=2, anchor=3)
seg('IC2_tl', 1.15, LY, 9.55, LY, color=SLATE, arrow=True, wt=2.0)
def coin(name, cx, d=0.26):
    c = box(name, cx - d/2, LY - d/2, d, d, fill=ORANGE, line=WHITE, shape=9, lw=1.5)
    txt(name, 0, 0, 0, 0, '₩', 10, True, WHITE, align=2, anchor=3, target=c)
def phase(name, cx, t):
    txt(name, cx - 0.8, LY+0.2, 1.6, 0.22, t, 10, False, GRAY, align=2, anchor=3)
def pchip(name, cx, wd, t):
    chip(name, cx, LY-0.4, wd, t)
coin('IC2_coin1', 2.2); pchip('IC2_pay1', 2.2, 0.75, '이사'); phase('IC2_ph1', 2.2, '입주 전')
coin('IC2_coin2', 4.2); pchip('IC2_pay2', 4.2, 1.35, '가구·가전 구매'); phase('IC2_ph2', 4.2, '입주')
for k, cx in enumerate([5.9, 6.55, 7.2, 7.85, 8.5, 9.15]):
    coin(f'IC2_coin3_{k+1}', cx, d=0.22)
pchip('IC2_pay3', 7.52, 1.5, '케어 구독 (매달)'); phase('IC2_ph3', 7.52, '사는 동안')

txt('IC2_src', 0.42, 5.27, 9.16, 0.16, '자료: 팀 시나리오, MVP 뒤 확인. 돈 버는 방식은 BUSINESS MODEL 장', 8.55, False, GRAY, anchor=3)

p.Save()
print('slide', s.SlideIndex, 'id', s.SlideID, 'count', p.Slides.Count, p.FullName)
if png: s.Export(png.replace('/', chr(92)), 'PNG', 2000, 1125)
