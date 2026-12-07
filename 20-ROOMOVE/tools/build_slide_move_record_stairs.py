# 이사 기록 계단식 확장 장표: 열린 1513 덱 라인업 장(SlideID 326) 바로 뒤에 추가
import win32com.client as w, sys
I=72.0
app=w.GetActiveObject('PowerPoint.Application')
p=None
for x in app.Presentations:
    if x.FullName.endswith('구글 1513.pptx'): p=x
lu=p.Slides.FindBySlideID(326); pos=lu.SlideIndex+1
# 이미 만든 게 있으면 지움(재실행용)
for i in range(p.Slides.Count,0,-1):
    s=p.Slides(i)
    if any(sh.Name=='ST_title' for sh in s.Shapes): s.Delete()
pos=p.Slides.FindBySlideID(326).SlideIndex+1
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

# 라벨·제목·자료 (SCALE-UP·LINEUP 장과 같은 자리·크기)
txt('ST_label',0.57,0.39,4.17,0.2,'SCALE-UP',8,True,'3D38F5',spacing=1)
txt('ST_title',0.57,0.62,8.88,0.42,'이사 때 남은 기록이 쌓일수록 다음 서비스를 엽니다',21,True,'111113')
txt('ST_src',0.56,4.98,8.87,0.2,'자료: 당사 판단. 시기는 BM v5 단계(1년 차 이사, 2년 차부터 커머스·케어 구독). 다음 이사·매물은 중개사 제휴 가설(직접 중개 안 함), 숫자 확인 뒤 3년 차 이후',8,False,'6B6B70')

X0=1.47; CW=1.92; GAP=0.08
cols=[X0+i*(CW+GAP) for i in range(4)]
# 왼쪽 행 이름
BASE=2.72   # 서비스 계단 바닥
txt('ST_row_svc',0.56,1.9,0.8,0.25,'서비스',9,True,'6B6B70')
line=s.Shapes.AddLine(0.56*I,(BASE+0.06)*I,9.44*I,(BASE+0.06)*I); line.Line.ForeColor.RGB=rgb('D4D4D8'); line.Line.Weight=0.75; line.Name='ST_rule1'
txt('ST_row_cus',0.56,2.88,0.8,0.25,'고객',9,True,'6B6B70')
line=s.Shapes.AddLine(0.56*I,3.24*I,9.44*I,3.24*I); line.Line.ForeColor.RGB=rgb('D4D4D8'); line.Line.Weight=0.75; line.Name='ST_rule2'
txt('ST_row_dat',0.56,3.32,0.8,0.25,'데이터',9,True,'6B6B70')
txt('ST_row_dat2',0.56,3.52,0.85,0.5,'쌓인 기록이\n다음 단계를 받침',7.5,False,'9A9AA1')

steps=[('01','이사','1년 차','이삿날 하나로 업체 일정을\n자동으로 맞추고 예약','이삿날이 정해진 가족'),
       ('02','커머스','2년 차','새집 배치에 맞춘\n가구·가전 추천','입주 직후 가족'),
       ('03','케어 구독','2년 차부터','에어컨 청소·필터·하자 보수를\n때맞춰 챙김','살고 있는 가족'),
       ('04','다음 이사·매물','3년 차 이후 · 가설','다음 집과 이사 시점을\n먼저 제안(중개사 제휴)','다음 이사를 앞둔 가족')]
for i,(no,name,yr,svc,cus) in enumerate(steps):
    x=cols[i]; top=1.88-i*0.26; h=BASE-top
    hyp=(i==3)
    box(f'ST_step{i+1}',x,top,CW,h,fill=None if hyp else 'E9E8FF',line='3D38F5' if hyp else None,dash=hyp)
    c=box(f'ST_no{i+1}',x+0.1,top+0.09,0.22,0.22,fill='3D38F5',shape=9)
    txt(f'ST_no{i+1}',0,0,0,0,no,7,True,'FFFFFF',align=2,anchor=3,target=c)
    c.TextFrame.MarginLeft=c.TextFrame.MarginRight=c.TextFrame.MarginTop=c.TextFrame.MarginBottom=0
    txt(f'ST_name{i+1}',x+0.38,top+0.07,CW-0.45,0.25,name,11,True,'111113')
    txt(f'ST_year{i+1}',x+0.1,top+0.34,CW-0.2,0.16,yr,8,True,'3D38F5' if i>0 else '6B6B70')
    txt(f'ST_svc{i+1}',x+0.1,top+0.52,CW-0.15,0.3,svc,8.5,False,'111113')
    txt(f'ST_cus{i+1}',x,2.9,CW,0.25,cus,9,True,'111113')
    if i<3:  # 계단 사이 화살표(위로)
        pass

# 데이터 기둥: 아래에서 위로 쌓임. 지난 기록(연보라 얇은 칸) + 이번에 새로 남는 기록(파랑)
old=['이사 기록','구매·시공 기록','관리 이력']
new=[('두 집 스캔, 가구 배치도,\n이삿날, 업체 일정 기록','→ 커머스 추천에 씀'),
     ('구매한 가구·가전, 설비 목록,\n시공 기록','→ 케어 챙길 시기 계산에 씀'),
     ('관리 이력, 입주 연차','→ 다음 이사·매물 제안에 씀'),
     ('그 집의 배치·설비·시공 기록과\n업체 약속 기록','')]
FLOOR=4.86; SEG=0.24; NEWH=0.64; BW=1.62
for i in range(4):
    x=cols[i]
    y=FLOOR
    for k in range(i):
        y-=SEG
        b=box(f'ST_old{i+1}_{k+1}',x,y,BW,SEG-0.02,fill='E9E8FF')
        txt(f'ST_old{i+1}_{k+1}',0,0,0,0,old[k],7.5,True,"6B6B70",anchor=3,target=b)
        b.TextFrame.MarginTop=b.TextFrame.MarginBottom=0
    y-=NEWH
    last=(i==3)
    b=box(f'ST_new{i+1}',x,y,BW,NEWH-0.02,fill='2A2A2E' if last else '3D38F5')
    t1,t2=new[i]
    txt(f'ST_new{i+1}',0,0,0,0,t1+('\n'+t2 if t2 else ''),7.5,True,'FFFFFF',anchor=3,target=b)
    if t2:
        tr=b.TextFrame.TextRange.Paragraphs(3); tr.Font.Bold=False; tr.Font.Color.RGB=rgb('E9E8FF')
    if not last:  # 다음 기둥으로 넘겨줌
        a=s.Shapes.AddShape(33,(x+BW+0.06)*I,(y+NEWH/2-0.09)*I,0.3*I,0.18*I)  # 오른쪽 화살표
        a.Name=f'ST_arrow{i+1}'; a.Fill.Solid(); a.Fill.ForeColor.RGB=rgb('3D38F5'); a.Line.Visible=False; a.Shadow.Visible=False
p.Save()
print('inserted at',s.SlideIndex,'id',s.SlideID,'count',p.Slides.Count)
s.Export(sys.argv[1],"PNG",2000,1125)
