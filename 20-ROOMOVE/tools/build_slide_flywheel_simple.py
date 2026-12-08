# 간결 플라이휠 장(여러 집의 기록 플라이휠 장 바로 뒤) — 2026-12-09 사용자 "18장 플라이휠은 글이 많아 직관적이지 않다"
# 바퀴 하나: 가운데 '여러 집의 기록', ① 이용 가구 ↑ → ② 기록 ↑ → ③ 추천·배정·견적 정확 ↑ → ④ 업체·판매사 ↑ → ①
# 바퀴 바깥: 쌓이는 기록 칩 6개. 아래 한 줄. 표·숫자·법 문구 없음.
# 양식: ROOMOVE 최종 파일(회색 배경, CJ ONLYONE, 남색·주황, BUSINESS MODEL 라벨, 로고)
# 사용: python build_slide_flywheel_simple.py final|work [png경로]
#   final: 열린 'ROOMOVE 최종' 덱, work: 열린 '구글 1513' 덱. 둘 다 여러 집의 기록 장(FW_src 도형이 있는 장) 바로 뒤.
# 다시 돌리면 이전에 만든 장(FS_src 도형이 있는 장)을 지우고 새로 만든다.
import win32com.client as w, sys, time, math
I = 72.0
FONT = 'CJ ONLYONE'
NAVY = '042455'; SLATE = '627693'; ORANGE = 'FE5900'
BG = 'F0F0F0'; WHITE = 'FFFFFF'; GRAY = '888888'; BLACK = '000000'; DARK = '555555'

def rgb(h):
    h = h.lstrip('#'); return int(h[4:6], 16) << 16 | int(h[2:4], 16) << 8 | int(h[0:2], 16)

mode = sys.argv[1]
png = sys.argv[2] if len(sys.argv) > 2 else None
app = w.GetActiveObject('PowerPoint.Application')
key = 'ROOMOVE 최종' if mode == 'final' else '구글 1513'
p = next(x for x in app.Presentations if key in x.Name)

def has(sl, name): return any(sh.Name == name for sh in sl.Shapes)
for i in range(p.Slides.Count, 0, -1):
    if has(p.Slides(i), 'FS_src'): p.Slides(i).Delete()
anchor = next(p.Slides(i) for i in range(1, p.Slides.Count + 1) if has(p.Slides(i), 'FW_src'))
s = p.Slides.AddSlide(anchor.SlideIndex + 1, anchor.CustomLayout)
for i in range(s.Shapes.Count, 0, -1): s.Shapes(i).Delete()
s.FollowMasterBackground = 0
s.Background.Fill.Solid(); s.Background.Fill.ForeColor.RGB = rgb(BG)
s.DisplayMasterShapes = anchor.DisplayMasterShapes

def box(name, x, y, wd, h, fill=None, line=None, shape=1, lw=1.0, radius=None, dash=False):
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

def seg(name, x1, y1, x2, y2, color=NAVY, arrow=False, wt=2.0):
    l = s.Shapes.AddLine(x1*I, y1*I, x2*I, y2*I); l.Name = name
    l.Line.ForeColor.RGB = rgb(color); l.Line.Weight = wt
    if arrow: l.Line.EndArrowheadStyle = 2; l.Line.EndArrowheadLength = 2; l.Line.EndArrowheadWidth = 2
    return l

def numdot(name, cx, cy, n, d=0.3, size=11.4):
    c = box(name, cx - d/2, cy - d/2, d, d, fill=ORANGE, shape=9)
    txt(name, 0, 0, 0, 0, str(n), size, True, WHITE, align=2, anchor=3, target=c)

# 머리: 라벨 + 로고(앞 장 로고 복사)
txt('FS_label', 0.42, 0.42, 2.5, 0.2, 'BUSINESS MODEL', 11.4, True, BLACK, anchor=3)
logo = next(sh for sh in anchor.Shapes if sh.Name == 'FW_logo')
logo.Copy(); time.sleep(0.4)
lg = s.Shapes.Paste()(1); lg.Name = 'FS_logo'; lg.Left = logo.Left; lg.Top = logo.Top

# 바퀴
CX, CY, RX, RY = 5.0, 2.82, 1.75, 1.3
box('FS_ring', CX - RX, CY - RY, 2*RX, 2*RY, line=SLATE, shape=9, lw=2.5)
for k, t in enumerate([-40, 40, 140, 220]):          # 마디 사이 시계 방향 표시
    r = math.radians(t)
    px, py = CX + RX*math.cos(r), CY + RY*math.sin(r)
    dx, dy = -RX*math.sin(r), RY*math.cos(r)
    n = math.hypot(dx, dy); ux, uy = dx/n*0.14, dy/n*0.14
    ar = seg(f'FS_dir{k+1}', px - ux, py - uy, px + ux, py + uy, color=ORANGE, arrow=True, wt=3.25)
    ar.Line.EndArrowheadLength = 3; ar.Line.EndArrowheadWidth = 3

HD = 1.36
box('FS_hub', CX - HD/2, CY - HD/2, HD, HD, fill=NAVY, shape=9)
txt('FS_hub_t', CX - HD/2, CY - 0.2, HD, 0.4, '여러 집의\n기록', 14, True, WHITE, align=2, anchor=3)

def node(k, cx, cy, wd, title, sub):
    h = 0.66
    box(f'FS_n{k}', cx - wd/2, cy - h/2, wd, h, fill=WHITE, line=NAVY, shape=5, lw=1.5, radius=0.3)
    numdot(f'FS_n{k}_no', cx - wd/2 + 0.06, cy - h/2 + 0.04, k)
    txt(f'FS_n{k}_t', cx - wd/2, cy - h/2 + 0.08, wd, 0.28, title, 13.5, True, NAVY, align=2, anchor=3)
    txt(f'FS_n{k}_d', cx - wd/2, cy - h/2 + 0.39, wd, 0.2, sub, 10, False, DARK, align=2, anchor=3)

node(1, CX, CY - RY, 2.75, '이용 가구 ↑', '이사로 들어와 사는 동안 계속 이용')
node(2, CX + RX, CY, 1.85, '기록 ↑', '이사·구매·케어마다 남음')
node(3, CX, CY + RY, 2.75, '추천·배정·견적 정확 ↑', '비슷한 집 기록으로 미리 맞힘')
node(4, CX - RX, CY, 1.85, '업체·판매사 ↑', '맞는 고객이 와서 더 참여')

# 바퀴 바깥: 쌓이는 기록 칩 6개(왼쪽 셋, 오른쪽 셋)
chips = [('나이대·가족별 취향', 1.3, 1.62), ('실제 배치 결과', 1.3, 2.82), ('업체 실적', 1.3, 4.02),
         ('이사 시기', 8.7, 1.62), ('고장·교체 주기', 8.7, 2.82), ('사는 동안 구매', 8.7, 4.02)]
CW, CH = 1.66, 0.38
for k, (t, cx, cy) in enumerate(chips):
    c = box(f'FS_c{k+1}', cx - CW/2, cy - CH/2, CW, CH, fill=WHITE, line=SLATE, shape=5, lw=1.0, radius=0.5, dash=True)
    txt(f'FS_c{k+1}', 0, 0, 0, 0, t, 11, True, BLACK, align=2, anchor=3, target=c)
txt('FS_c_lbl_l', 0.47, 1.18, 1.66, 0.2, '쌓이는 기록', 10, False, GRAY, align=2, anchor=3)
txt('FS_c_lbl_r', 7.87, 1.18, 1.66, 0.2, '쌓이는 기록', 10, False, GRAY, align=2, anchor=3)

# 아래 한 줄
b = box('FS_band', 2.6, 4.66, 4.8, 0.42, fill=NAVY, shape=5, radius=0.5)
txt('FS_band', 0, 0, 0, 0, '이용하는 집이 늘수록 더 정확해집니다', 13, True, WHITE, align=2, anchor=3, target=b)

txt('FS_src', 0.42, 5.27, 9.16, 0.16, '자료: 팀 시나리오, MVP 뒤 확인', 8.55, False, GRAY, anchor=3)

p.Save()
print('slide', s.SlideIndex, 'id', s.SlideID, 'count', p.Slides.Count, p.FullName)
if png: s.Export(png.replace('/', chr(92)), 'PNG', 2000, 1125)
