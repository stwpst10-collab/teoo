# 이사 기록 계단식 확장 장표: 열린 1513 덱 라인업 장(SlideID 326) 바로 뒤에 추가
import win32com.client as w, sys
I=72.0
app=w.GetActiveObject('PowerPoint.Application')
p=None
for x in app.Presentations:
    if x.FullName.endswith('구글 1513.pptx'): p=x
lu=p.Slides.FindBySlideID(326)
for i in range(p.Slides.Count,0,-1):
    s=p.Slides(i)
    if any(sh.Name=='FL_src' for sh in s.Shapes): s.Delete()
pos=p.Slides.FindBySlideID(332).SlideIndex+1
s=p.Slides.AddSlide(pos, lu.CustomLayout)
for i in range(s.Shapes.Count,0,-1): s.Shapes(i).Delete()
def rgb(h): h=h.lstrip('#'); return int(h[4:6],16)<<16|int(h[2:4],16)<<8|int(h[0:2],16)
def box(name,x,y,wd,h,fill=None,line=None,dash=False,shape=1):
    sh=s.Shapes.AddShape(shape,x*I,y*I,wd*I,h*I); sh.Name=name
    if fill: sh.Fill.Visible=True; sh.Fill.Solid(); sh.Fill.ForeColor.RGB=rgb(fill)
    else: sh.Fill.Visible=False
    if line:
        sh.Line.Visible=True; sh.Line.ForeColor.RGB=rgb(line); sh.Line.Weight=1
        if dash: sh.Line.DashStyle=4
    else: sh.Line.Visible=False
    sh.Shadow.Visible=False
    return sh
def txt(name,x,y,wd,h,t,size,bold=False,color='111113',align=1,anchor=1,target=None,spacing=None):
    sh=target or s.Shapes.AddTextbox(1,x*I,y*I,wd*I,h*I)
    sh.Name=name
    tf=sh.TextFrame; tf.WordWrap=True; tf.AutoSize=0
    tf.MarginLeft=tf.MarginRight=0 if target is None else 5; tf.MarginTop=tf.MarginBottom=0 if target is None else 3
    tf.VerticalAnchor=anchor
    tr=tf.TextRange; tr.Text=t
    tr.Font.Name='Malgun Gothic'; tr.Font.NameFarEast='Malgun Gothic'; tr.Font.Size=size; tr.Font.Bold=bold; tr.Font.Color.RGB=rgb(color)
    tr.ParagraphFormat.Alignment=align
    tr.ParagraphFormat.SpaceWithin=1.0
    if spacing: sh.TextFrame2.TextRange.Font.Spacing=spacing
    sh.TextFrame2.TextRange.ParagraphFormat.WordWrap=-1
    sh.TextFrame2.TextRange.LanguageID=1042
    return sh
def hline(name,y):
    l=s.Shapes.AddLine(0.56*I,y*I,9.44*I,y*I); l.Line.ForeColor.RGB=rgb('D4D4D8'); l.Line.Weight=0.75; l.Name=name


import time
NL = chr(10)
LU = p.Slides.FindBySlideID(326)
BLUE='3D38F5'; LAV='E9E8FF'
STAGE=['B9B6FF','8E8AFF','5F5BF7','3D38F5','2A2A2E']
G=0.05; W4=1.55; W5=8.88-4*W4-4*G
cols=[0.56+i*(W4+G) for i in range(5)]
cw=[W4]*4+[W5]
cx=[cols[i]+cw[i]/2 for i in range(5)]

def paste_icon(names, cxx, cyy, h):
    LU.Shapes.Range(names).Copy(); time.sleep(0.3)
    pr=s.Shapes.Paste()
    if pr.Count>1: pr=pr.Group()
    else: pr=pr(1)
    pr.LockAspectRatio=-1; pr.Height=h*I
    pr.Left=cxx*I-pr.Width/2; pr.Top=cyy*I-pr.Height/2
    return pr

names=['새집 배치 보기','업체 추천과 예약','이사 매니저','가구·가전 구매','케어 구독']
icons=[['LU_pic1'],['LU_pic2'],['LU_pic3'],
       ['LU_icon4_circle','LU_icon4_back','LU_icon4_seat','LU_icon4_armL','LU_icon4_armR'],
       ['LU_icon_circle5','LU_icon_roof5','LU_icon_body5','LU_icon_door5']]
chips=['평면·배치도','시공 부위·날짜','업체 약속','가전 모델·설치일','방문·관리 이력']
CT=0.3; CH=0.82
for i in range(5):
    x=cols[i]; last=(i==4)
    box(f'FL_card{i+1}',x,CT,cw[i],CH,fill=BLUE if last else LAV)
    paste_icon(icons[i],cx[i],CT+CH/2,0.64 if i<3 else 0.6)
    c=box(f'FL_no{i+1}',x,CT+CH+0.08,0.26,0.26,fill=BLUE,shape=9)
    txt(f'FL_no{i+1}',0,0,0,0,f'0{i+1}',8,True,'FFFFFF',align=2,anchor=3,target=c)
    c.TextFrame.MarginLeft=c.TextFrame.MarginRight=c.TextFrame.MarginTop=c.TextFrame.MarginBottom=0
    txt(f'FL_name{i+1}',x+0.32,CT+CH+0.06,cw[i]-0.32,0.3,names[i],10.5,True,'111113',anchor=3)
    # 새로 남는 기록 칩 (단계 색)
    chw=1.42 if i<4 else 1.6
    ch=box(f'FL_chip{i+1}',cx[i]-chw/2,1.58,chw,0.38,fill=STAGE[i],shape=5)
    ch.Adjustments.SetItem(1,0.5)
    txt(f'FL_chip{i+1}',0,0,0,0,chips[i],11,True,'111113' if i<2 else 'FFFFFF',align=2,anchor=3,target=ch)
    ch.TextFrame.MarginLeft=ch.TextFrame.MarginRight=2

# 기능 노드: 05에 4개(위→아래: 04,03,02,01 기록), 04에 1개(01 기록)
NH=0.4
lanes={3:2.36,2:2.84,1:3.32,0:3.8}
func5={3:'세척·필터 알림',2:'잘한 업체 재배정',1:'보증 끝나기 전 점검',0:'기사에게 집 구조 공유'}
for k,y in lanes.items():
    nb=box(f'FL_f5_{k+1}',cols[4]+0.12,y-NH/2,W5-0.24,NH,fill=BLUE,shape=5)
    nb.Adjustments.SetItem(1,0.3)
    txt(f'FL_f5_{k+1}',0,0,0,0,func5[k],12,True,'FFFFFF',align=2,anchor=3,target=nb)
L4=4.28
nb=box('FL_f4_1',cols[3]+0.06,L4-NH/2,W4-0.12,NH,fill=BLUE,shape=5)
nb.Adjustments.SetItem(1,0.3)
txt('FL_f4_1',0,0,0,0,'맞는 가구 추천',11,True,'FFFFFF',align=2,anchor=3,target=nb)
nb.TextFrame.MarginLeft=nb.TextFrame.MarginRight=2

def seg(name,x1,y1,x2,y2,arrow=False):
    l=s.Shapes.AddLine(x1*I,y1*I,x2*I,y2*I); l.Name=name
    l.Line.ForeColor.RGB=rgb(BLUE); l.Line.Weight=1.75
    if arrow: l.Line.EndArrowheadStyle=2
    return l
# 기록 칩 → 뒤 단계 기능 (꺾은 선, 왼쪽 칩일수록 아래 길 → 교차 없음)
for k,y in lanes.items():
    seg(f'FL_v{k+1}',cx[k],1.96,cx[k],y)
    seg(f'FL_h{k+1}',cx[k],y,cols[4]+0.12,y,arrow=True)
# 01 기록 → 04 가구 추천
seg('FL_v1b',cx[0],lanes[0],cx[0],L4)
seg('FL_h1b',cx[0],L4,cols[3]+0.06,L4,arrow=True)

# 아래: 한 집 기록이 단계마다 쌓임
BOT=4.9; SH=0.085
for i in range(5):
    y=BOT
    for k in range(i+1):
        y-=SH
        b=box(f'FL_bar{i+1}_{k+1}',cols[i],y,cw[i],SH,fill=STAGE[k])
txt('FL_bar_tag',cols[0],BOT-0.4,1.6,0.22,'한 집 기록',9,True,'6B6B70')

txt('FL_src',0.56,5.0,8.88,0.18,'자료: 제품 라인업(앞 장) 기준 시나리오. 칩은 그 단계에서 새로 남는 기록, 파란 칸은 그 기록을 쓰는 뒤 단계 기능. 실제 사용은 MVP 뒤 확인',8,False,'6B6B70')
p.Save()
print('slide',s.SlideIndex,'id',s.SlideID,'count',p.Slides.Count)
s.Export(sys.argv[1],"PNG",2000,1125)
