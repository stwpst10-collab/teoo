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
    if any(sh.Name=='CR_label' for sh in s.Shapes): s.Delete()
st=[p.Slides(i) for i in range(1,p.Slides.Count+1) if any(sh.Name=='ST_title' for sh in p.Slides(i).Shapes)][0]
pos=st.SlideIndex+1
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


NL = chr(10)
txt('CR_label',0.56,0.36,6,0.2,'이사 때 남긴 기록 → 케어 구독',8,True,'3D38F5',spacing=1)
txt('CR_src',0.56,5.0,8.88,0.18,'자료: 제품 라인업(앞 장) 기준 시나리오. 기록을 케어에 쓰는 방식은 MVP 뒤 확인',8,False,'6B6B70')
GAP=0.1; CW=(8.88-4*GAP)/5
cols=[0.56+i*(CW+GAP) for i in range(5)]
names=['새집 배치 보기','업체 추천과 예약','이사 매니저','가구·가전 구매','케어 구독']
recs=[['두 집 평면·치수','가구 크기','새집 배치도'],
      ['업체별 작업 내역','시공 부위·자재','작업 날짜'],
      ['이삿날·변경 이력','업체 약속 기록'],
      ['가구·가전 모델명','구매일','설치 위치'],
      ['01~04 기록을','한 집 기록으로 받음','+ 방문 날짜·작업 내용']]
uses=['방문 기사에게 집 구조를 미리 보내 현장 견적 없이 바로 작업',
      '하자 보수 보증기간이 끝나기 전에 점검 제안',
      '일을 잘한 업체를 다시 배정하고 가족 일정에 맞춰 예약',
      '에어컨 모델·설치일로 세척 시기와 맞는 필터 알림',
      '받은 기록으로 다음 방문 시기를 계산해 미리 알림']
HB=1.38
for i in range(5):
    x=cols[i]; top=0.72+(4-i)*0.06; hh=HB-top; last=(i==4)
    box(f'CR_step{i+1}',x,top,CW,HB-top,fill='3D38F5' if last else 'E9E8FF')
    c=box(f'CR_no{i+1}',x+0.1,top+(hh-0.28)/2,0.28,0.28,fill='FFFFFF' if last else '3D38F5',shape=9)
    txt(f'CR_no{i+1}',0,0,0,0,f'0{i+1}',8.5,True,'3D38F5' if last else 'FFFFFF',align=2,anchor=3,target=c)
    c.TextFrame.MarginLeft=c.TextFrame.MarginRight=c.TextFrame.MarginTop=c.TextFrame.MarginBottom=0
    txt(f'CR_name{i+1}',x+0.45,top,CW-0.47,hh,names[i],10.5,True,'FFFFFF' if last else '111113',anchor=3)
    b=box(f'CR_rec{i+1}',x,1.48,CW,1.22,fill='F3F3F5')
    txt(f'CR_rec{i+1}',0,0,0,0,('받는 기록' if last else '남는 기록')+NL+NL.join(recs[i]),14.5,True,'111113',target=b)
    tf=b.TextFrame; tf.MarginLeft=tf.MarginRight=10; tf.MarginTop=10
    p1=tf.TextRange.Paragraphs(1); p1.Font.Size=9.5; p1.Font.Color.RGB=rgb('6B6B70'); p1.ParagraphFormat.SpaceAfter=4
    a=s.Shapes.AddShape(36,(x+CW/2-0.16)*I,2.76*I,0.32*I,0.26*I); a.Name=f'CR_arrow{i+1}'
    a.Fill.Solid(); a.Fill.ForeColor.RGB=rgb('2A2A2E' if last else '3D38F5'); a.Line.Visible=False; a.Shadow.Visible=False
    b=box(f'CR_use{i+1}',x,3.08,CW,1.8,fill='2A2A2E' if last else '3D38F5')
    txt(f'CR_use{i+1}',0,0,0,0,'케어 구독에서'+NL+uses[i],16.5,True,'FFFFFF',target=b)
    tf=b.TextFrame; tf.MarginLeft=tf.MarginRight=10; tf.MarginTop=14
    p1=tf.TextRange.Paragraphs(1); p1.Font.Size=9.5; p1.Font.Color.RGB=rgb('9A9AA1' if last else 'C9C7FF'); p1.ParagraphFormat.SpaceAfter=4
for sh in s.Shapes:
    if sh.Name.startswith('CR_name'): sh.TextFrame.VerticalAnchor=3; sh.TextFrame.MarginLeft=0
p.Save()
print('care slide',s.SlideIndex,'id',s.SlideID,'count',p.Slides.Count)
s.Export(sys.argv[1],"PNG",2000,1125)
