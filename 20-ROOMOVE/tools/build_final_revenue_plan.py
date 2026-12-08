import win32com.client, sys
app=win32com.client.GetActiveObject("PowerPoint.Application")
p=[x for x in app.Presentations if "최종" in x.Name and "Downloads" in x.FullName][0]
TAG="REVPLAN_FINAL"
def rgb(h): h=int(h,16); return ((h&0xFF)<<16)|(h&0xFF00)|((h>>16)&0xFF)
# remove previous build
for i in range(p.Slides.Count,0,-1):
    if p.Slides(i).Tags(TAG)=="1": p.Slides(i).Delete()
src=p.Slides(16)
assert "149" in src.Shapes("Text 1").TextFrame.TextRange.Text
s=src.Duplicate()(1)
s.Tags.Add(TAG,"1")
S=s.Shapes
proto={n:S(n) for n in ["Text 0","Text 1","Text 2","Text 3","Text 4","Text 8","Text 11","Text 17","Shape 10","Image 0"]}
NAVY,ORANGE,GRAY,LINE,DARK="042455","FE5900","929292","E6E6E6","111111"
made=[]
def txt(pn,text,L,T,W,H,size=None,bold=None,color=None,align=None,wrap=False,name=None):
    sh=proto[pn].Duplicate()(1)
    sh.Left,sh.Top,sh.Width,sh.Height=L,T,W,H
    tf=sh.TextFrame; tf.WordWrap=-1 if wrap else 0; tf.AutoSize=0
    tf.TextRange.Text=text
    tf.VerticalAnchor=1
    pf=tf.TextRange.ParagraphFormat
    pf.LineRuleBefore=-1; pf.SpaceBefore=0; pf.LineRuleAfter=-1; pf.SpaceAfter=0
    pf.LineRuleWithin=-1; pf.SpaceWithin=1.0
    f=tf.TextRange.Font
    if size: f.Size=size
    if bold is not None: f.Bold=-1 if bold else 0
    if color: f.Color.RGB=rgb(color)
    if align: tf.TextRange.ParagraphFormat.Alignment=align
    sh.Width,sh.Height=W,H
    if name: sh.Name=name
    return sh
def box(L,T,W,H,fill,shape=1,adj=None,name=None):
    sh=S.AddShape(shape,L,T,W,H); sh.Line.Visible=0; sh.Fill.ForeColor.RGB=rgb(fill); sh.Fill.Solid()
    sh.Shadow.Visible=0
    if adj is not None: sh.Adjustments.SetItem(1,adj)
    if name: sh.Name=name
    return sh
def pill(text,L,T,W,H=17):
    b=proto["Shape 10"].Duplicate()(1); b.Left,b.Top,b.Width,b.Height=L,T,W,H
    t=txt("Text 11",text,L,T+0.5,W,H-3,size=9.5,bold=True,align=2)
    t.TextFrame.VerticalAnchor=3; t.Top=T if False else t.Top
    return b,t
# ---- header: label, title ----
lab=S("Text 0"); lab.TextFrame.TextRange.Text="REVENUE PLAN"; lab.TextFrame.WordWrap=0
ttl=S("Text 1"); ttl.TextFrame.WordWrap=0; ttl.TextFrame.TextRange.Text="5년 차 매출 150억, 40%는 이사 밖에서"
ttl.Width=520; ttl.Left=100; ttl.TextFrame.TextRange.ParagraphFormat.Alignment=2
src_line=S("Text 17"); src_line.TextFrame.TextRange.Text="자료: 당사 추정(BM v5 5개년 손익). 수수료만 매출. 커머스 거래액 = 커머스 수수료 ÷ 수수료율 10%, 케어 구독 가구는 어림값"
src_line.Width=640; src_line.TextFrame.WordWrap=0; src_line.Top=372
# delete old chart shapes from duplicated slide
for n in ["Text 2","Text 3","Text 4","Text 5","Text 6","Text 7","Text 8","Text 9","Shape 10","Text 11","Shape 12","Text 13","Text 14","Text 15","Text 16","Shape 18","Shape 19","Shape 20","Shape 21","Shape 22","Shape 23"]:
    pass  # deleted at end (protos needed)
# ---- left card: chart + table ----
CL,CT,CW,CH=30,100,368,262
box(CL,CT,CW,CH,"FFFFFF",5,0.04,"rp_card_left")
txt("Text 3","5개년 매출(단위: 억 원)",CL+14,CT+10,150,16,size=10.5,bold=True,align=1)
# legend
legend=[("이사","B5B5B5"),("커머스",NAVY),("케어 구독",ORANGE)]
lx=CL+190
for name,col in legend:
    box(lx,CT+14,7,7,col)
    t=txt("Text 17",name,lx+9,CT+10.5,50,16,size=8.5,align=1); t.TextFrame.TextRange.Font.Color.RGB=rgb("555555")
    lx+= 9+len(name)*9+14
xs=[CL+110+i*56 for i in range(5)]   # column centres
base=CT+168; top=CT+52
mv=[0.21101157,1.89910413,17.09193717,39.311455491,90.41634762929998]
cm=[0,0.4193728,5.16626264,13.594539111999998,32.637147989599995]
ca=[0,0.0798336,3.47675328,10.631041343999998,26.559002131199993]
tot=[a+b+c for a,b,c in zip(mv,cm,ca)]
k=(base-top)/max(tot)
def poly(lo,hi,col,name):
    ff=S.BuildFreeform(0,xs[0],base-hi[0]*k)
    for x,v in list(zip(xs,hi))[1:]: ff.AddNodes(0,0,x,base-v*k)
    for x,v in list(zip(xs,lo))[::-1]: ff.AddNodes(0,0,x,base-v*k)
    ff.AddNodes(0,0,xs[0],base-hi[0]*k)
    sh=ff.ConvertToShape(); sh.Fill.ForeColor.RGB=rgb(col); sh.Fill.Solid(); sh.Line.Visible=0; sh.Name=name; return sh
z=[0]*5
l1=mv; l2=[a+b for a,b in zip(mv,cm)]
poly(z,l1,"B5B5B5","rp_area_move"); poly(l1,l2,NAVY,"rp_area_com"); poly(l2,tot,ORANGE,"rp_area_care")
ax=box(CL+14,base,CW-28,1,"D9D9D9",1,None,"rp_axis")
labels=["0.2억","2.4억","26억","64억","150억"]
for i,(x,v,l) in enumerate(zip(xs,tot,labels)):
    last=i==4
    y=base-v*k-(24 if last else 22)
    dx=-14 if i in (2,3) else 0
    txt("Text 8" if last else "Text 4",l,x-30+dx,y,60,20 if not last else 22,size=17 if last else 13,bold=True,align=2)
    txt("Text 3",f"{i+1}년 차",x-25,base+5,50,15,size=10,bold=True,align=2)
# event pills (navy) with dotted guide
pill("커머스/케어 구독 시작",xs[1]-48,base-74,96)
pill("영업이익 흑자",xs[2]-36,base-100,72)
for x,yt in [(xs[1],base-57),(xs[2],base-83)]:
    ln=S.AddLine(x,yt,x,base-(tot[1] if x==xs[1] else tot[2])*k-22 if x==xs[2] else base-20)
    ln.Line.ForeColor.RGB=rgb("9A9A9A"); ln.Line.DashStyle=3; ln.Line.Weight=0.75
# table
rows=[("이사 건수",["154","1,386","1.2만","2.9만","6.6만"]),
      ("커머스 거래액",["–","4.2억","52억","136억","326억"]),
      ("케어 구독 가구",["–","약 170","약 7천","약 2.2만","약 5.5만"])]
ty=base+26
for r,(name,vals) in enumerate(rows):
    y=ty+r*22
    t=txt("Text 17",name,CL+14,y,80,16,size=9.5,align=1); t.TextFrame.TextRange.Font.Color.RGB=rgb("555555")
    for x,v in zip(xs,vals):
        txt("Text 4",v,x-28,y,56,16,size=10,bold=True,align=2,color=(DARK if r==0 else NAVY))
    if r<2: box(CL+14,y+19,CW-28,0.75,LINE)
# ---- right cards ----
RL,RW=410,280
cards=[("1년 차","이사 매니저 출시, 제휴처 확보",["이사 154건"],["수도권 가구 이사 매니저 MVP","이삿짐/청소/인테리어 제휴처 확보","전환율/1건 처리 시간 측정"]),
       ("2~3년 차","커머스/케어 구독 시작, 흑자 전환",["이사 1.2만 건","케어 약 7천 가구"],["이사 기록으로 가구/가전 추천","에어컨 세척/청소/하자 보수 케어 구독","3년 차 영업이익 흑자"]),
       ("4~5년 차","지역 확대, 이사 외 매출 중심으로",["이사 6.6만 건","케어 약 5.5만 가구"],["커머스 거래액 326억 원","매출의 40%를 이사 밖에서","5년 차 영업이익률 30%"])]
gap=8; chh=(CH-2*gap)/3
for i,(tag,title,kpi,items) in enumerate(cards):
    T=CT+i*(chh+gap)
    box(RL,T,RW,chh,"FFFFFF",5,0.08,f"rp_card{i+1}")
    pw=52 if i==0 else 60
    pill(tag,RL+12,T+10,pw)
    txt("Text 3",title,RL+12+pw+8,T+9,RW-24-pw-8,18,size=11.5,bold=True,align=1)
    k1=txt("Text 8","\r".join(kpi),RL+12,T+36,86,34,size=10,bold=True,align=1,wrap=True)
    k1.TextFrame.TextRange.ParagraphFormat.SpaceWithin=1.15
    lst=txt("Text 17","\r".join("✓  "+x for x in items),RL+100,T+34,RW-112,40,size=8.5,align=1,wrap=True)
    lst.TextFrame.TextRange.Font.Color.RGB=rgb("333333")
    lst.TextFrame.TextRange.ParagraphFormat.SpaceWithin=1.2
# delete prototypes / old chart
for n in ["Text 2","Text 3","Text 4","Text 5","Text 6","Text 7","Text 8","Text 9","Shape 10","Text 11","Shape 12","Text 13","Text 14","Text 15","Text 16","Shape 18","Shape 19","Shape 20","Shape 21","Shape 22","Shape 23"]:
    S(n).Delete()
print("built slide", s.SlideIndex, s.SlideID)
