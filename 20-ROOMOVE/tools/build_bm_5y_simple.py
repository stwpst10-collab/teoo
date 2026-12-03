# -*- coding: utf-8 -*-
"""ROOMOVE 5년 BM 단순판 (2026-12-03, 상위 탭 지시: "엑셀은 최대한 가정을 단순하게, 바로바로 손익 따져볼 수 있게")

- 시트 두 장(기본안 / 흑자 조건), 구조는 같고 노란 칸 값만 다름. 드롭다운·민감도·코호트 시트 없음
- 노란 가정 19줄(2026-12-03 AI 자동 처리: 사람만 처리 건수 + 연도별 AI 비율 → 실효 처리 건수 계산 줄) → 그 아래 5년 손익표(매출 단계 5줄 → 합계 → 비용 → 영업손익 → 누적) → 비중·흑자 전환 연도 → 1가구 5년 계단
- 1~3년 차 출발점은 상세판 v5(`산출물/ROOMOVE 3개년 BM 2026-12-03 v5.xlsx`, 빌더 build_bm_3y_v4.py) 계산값. 상세판은 그대로 둠
- 고객 이용료 분리(2026-12-03, 사용자 "고객들한테 수수료 받을 수 있는 것도 BM에 추가해줘"): ① 이사 일정 조율을 ①-a 업체에게 받는 돈 / ①-b 고객 이용료('변경까지 맡기기', 이용률 × 건당 금액)로 나눔.
  예전 이사 1건 매출에 섞여 있던 소비자 이용료 4,000원(20% × 2만 원)을 옮긴 것이라 합계는 그대로. 새로 더한 돈 없음.
  고객 관리 구독(멤버십)은 넣지 않음(IR 덱 v3 맥락: '고객 멤버십은 안 함')
- 매물 제휴 대가는 중개사 월 정액 광고·제휴료만(리서치/매물 제휴 대가 범위 2026-12-03.md), 두 시나리오 모두 4년 차부터. 건당 소개료·성사 연동·중개사에게 주는 소개 대가는 넣지 않음

사용: python 20-ROOMOVE/tools/build_bm_5y_simple.py <출력 xlsx> [값 json 출력]
"""
import sys
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

YEL = PatternFill('solid', fgColor='FFF2CC')
SEC = PatternFill('solid', fgColor='F2F2F2')
KEY = PatternFill('solid', fgColor='DDEBF7')
HDR = PatternFill('solid', fgColor='1F3864')
BLUE = Font(color='0000FF')
B = Font(bold=True)
W = Font(bold=True, color='FFFFFF')
G = Font(color='808080', size=9)
T = Font(bold=True, size=14)
THIN = Side(style='thin', color='BFBFBF')
BOX = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
TOP = Border(top=Side(style='thin', color='000000'))
WRAP = Alignment(wrap_text=True, vertical='top')
YC = 'CDEFG'
F_WON = '#,##0;[Red]-#,##0'
F_EOK = '#,##0.00;[Red]-#,##0.00;"-"'
F_PCT = '0.0%;[Red]-0.0%;"-"'
F_CNT = '#,##0;[Red]-#,##0;"-"'

V5 = '상세판 v5 계산값'
# (키, 항목, 단위, 형식, 기본안 값, 흑자 조건 값, 근거(등급)·측정 방법)  값: 리스트 5개 = 연도별, 숫자 하나 = 5년 공통
INPUTS = [
    ('mv', '이사 건수(전체, 다음 이사 재이용 포함)', '건/년', F_CNT,
     [154, 1106, 3510, 3510, 3510], [154, 1290, 3510, 3510, 3510],
     f'1~3년 차 {V5}(퍼널 방문 × 가입 6% × 일정표 30% × 예약 30%, 제휴 유입 포함). 4~5년 차는 덱 SOM 3,510건(타깃 35.1만 가구의 1%)에서 멈춤: '
     '권역을 넓혀 SOM을 키울 근거(다른 권역 타깃 가구 수·전환율)가 아직 없어 넣지 않음. 등급: 팀 추정. 측정: MVP 퍼널 전환율'),
    ('rpp', '①-a 이사 1건: 업체에게 받는 돈(연결 수수료·인터넷·이사 업체 월 구독)', '원/건', F_CNT,
     [87950, 99343, 98719, 98719, 98719], [87950, 142760, 142369, 142369, 142369],
     f'{V5}에서 소비자 이용료 0.4만을 뺀 값(①-b로 옮김). 청소·에어컨·부분 시공 연결 수수료 6.8만(흑자 조건 11.2만: 청소 20%·부분 시공 5%) + 인터넷 연결 2만 '
     '+ 이사 업체 월 구독 1건당 환산 약 1.1만(2년 차부터, 요금은 계약 건수와 무관: 화물법 제34조의7). 4~5년 차는 3년 차와 같게. 등급: 업체 자료 + 팀 추정. 측정: 업체 5곳 인터뷰'),
    ('cs_use', "①-b 고객 이용료: '변경까지 맡기기' 이용률(이사 고객 중 결제)", '%', F_PCT, 0.20, 0.20,
     '상세판 v5 값 20%. 일정표·배치 미리 놓아 보기·업체 추천은 무료, 날짜가 바뀌면 매니저가 업체마다 다시 맞추는 것까지 맡길 때만 냄. 등급: 팀 추정(근거 없음). '
     '참고: 국내외 이사·홈서비스 중개 30곳 중 고객 기본 이용료를 받는 곳 없음(소비자 과금 동향 2026-12-03). 측정: MVP 결제 버튼 클릭·결제율. '
     '법적 상태: 회색(조건부). 이사 계약은 고객이 앱에서 직접 확정하고 ROOMOVE는 전달·연락만 해야 함. "이사 계약·변경 대행" 이름이면 위험(화물법 제2조 제4호·제34조의7 ②). 국토부 서면 질의 필요'),
    ('cs_price', "①-b 고객 이용료: 1건 금액(시험가)", '원/건', F_CNT, 20000, 20000,
     '시험가 1만~3만 원의 중간(과금 법적 범위·소비자 과금 동향 2026-12-03). 비교: 오늘의집 무빙패스 3만 원(쿠폰으로 돌려줌), 30평대 청소 하루 전 변경 위약금 약 12만·이사 당일 해제 약 24만 원(팀 계산). '
     '건당 정액이지만 이사 계약 성사가 아니라 일정 전체 관리의 대가로 설계(화물법 판정표 6·9번). 등급: 가정. 측정: MVP 1만·2만·3만 원 가격 시험'),
    ('cac', '신규 이사 1건 확보비(광고·제휴 섞은 값)', '원/건', F_CNT,
     [185185, 135055, 97721, 97721, 97721], [185185, 94313, 26781, 26781, 26781],
     f'{V5}에서 (광고비 + 새 제휴처 확보비) ÷ 이사 건수. 광고 유입 1건 18.5만 원(흑자 조건은 유료 광고 25%로 9.3만 원)을 제휴 비중으로 섞음(기본 3년 차 제휴 50%, 흑자 조건 80%). '
     '중개사에게 주는 건당 소개 대가(v5 1만 원)는 넣지 않음: 현금 대신 무료 도구·쿠폰(매물 제휴 대가 범위 2026-12-03 #10). '
     '다음 이사 재이용 고객에는 확보비를 쓰지 않음. 등급: 팀 추정(근거 없음). 측정: 채널별 유입 기록, 중개사·관리회사 3~5곳 제안'),
    ('conv', '② 관리 연결률(신규 이사 고객 중)', '%', F_PCT, 0.08, 0.08,
     '설비 정보를 가진 제휴처 고객의 실제 가입 약 8%(HomeServe 2019 연차보고서로 계산). 등급: 해외 공시 계산. '
     '측정: 입주 6개월 재문의율, 12개월 실제 재이용. 고객이 고른 업체에 업체 단위 동의로만(개인정보보호법 제17·22조)'),
    ('ret', '② 관리 고객 연 유지율', '%', F_PCT, 0.785, 0.785,
     '월 이탈 2% → (1 − 2%)^12 = 78.5%(Frontdoor 유지율 약 79%와 비슷). 부동산 거래 채널 고객 첫해 갱신 29% 사례가 있어 더 낮을 수 있음. 등급: 해외 공시. 측정: 첫 코호트 12개월'),
    ('mgy', '② 관리 고객 1가구 연 매출', '원/년', F_CNT, 56000, 56000,
     '연 5.5회(에어컨 2대·세탁기·방역) × 우리를 거치는 90% × 1회 매출 1.13만(관리 6.36만의 수수료 10% + 관리 업체 월 멤버십 9.9만 몫). '
     '단순판은 보수·렌탈 연결을 따로 두지 않음(상세판 v5에서 3년 차 0.04억). 등급: 업체 자료 + 팀 추정. 측정: 세척·방역 업체 5곳 인터뷰'),
    ('com1', '③ 커머스: 이사 1건 첫 주문 몫', '원/건', F_CNT,
     [0, 8880, 8880, 8880, 8880], [0, 8880, 8880, 8880, 8880],
     '2년 차부터(사용자 확정, 제휴만·직매입 없음). 연결 주문 40% × 74만 원 × 제휴 수수료 3%. 40%는 "어디서 샀든"을 포함한 미국 설문값(상한), 3%는 아마존 제휴 가구 요율. '
     '등급: 해외 설문·업체 자료. 측정: MVP 연결 주문 비율'),
    ('com2', '③ 커머스: 지난해까지 이사 고객 1가구 연 재구매 몫', '원/년', F_CNT, 4440, 4440,
     '재구매 연 20% × 74만 원 × 3%. 등급: 팀 추정(근거 없음). 측정: 연결 주문 고객 12개월 재구매'),
    ('reuse', '④ 다음 이사 재이용률(2년 전 이사 고객 대비)', '%', F_PCT, 0.12, 0.12,
     '2년 만기에 이사하는 비율 약 50% × 다음 이사에 다시 쓰는 비율 24% = 12%. 50%: 서울 아파트 갱신계약 비중 46.7%(언론 집계)의 나머지. '
     '24%: 미국 반복 구매자가 이전 중개사를 실제로 다시 쓴 비율(NAR 인용 언론, 의향 88%와 다름). 4년 뒤 이사는 넣지 않음(보수적). '
     '등급: 해외 언론 인용. 측정: 첫 코호트 2년 뒤 실측'),
    ('lst_n', '⑤ 다음 집 매물: 제휴 중개사 수(연평균)', '곳', F_CNT,
     [0, 0, 0, 10, 20], [0, 0, 0, 10, 20],
     '4년 차부터(첫 코호트의 다음 이사가 2년 만기로 3년 차 끝부터 생김). 5년 차 20곳 = 한 권역에서 2년 만기 이사 예정 약 1,750가구 ÷ 20곳 ≈ 1곳당 연 약 90가구. '
     '광고 주체는 중개사, 고객이 중개사를 직접 고름, ROOMOVE는 매물 선별·조율·계약 관여 안 함(공인중개사법 제2조·제18조의2 ③). 등급: 팀 추정. 측정: 중개사 3~5곳 제안'),
    ('lst_p', '⑤ 다음 집 매물: 중개사 1곳 월 정액 광고·제휴료', '원/월', F_CNT, 100000, 100000,
     '지역·기간 단위 정액만(연결 건수·계약 성사와 무관). 건당 소개료(회색)·성사 연동(금지)은 넣지 않음. 직방 빌라 기본 상품 월 20.4만~51만 원(VAT 별도, 업체 자료)보다 '
     '고객 수가 적어 서울 외 값의 절반으로 낮춤. 근거: 리서치/매물 제휴 대가 범위 2026-12-03.md. 등급: 팀 추정. 측정 필요: 중개사 제안으로 받아들일 금액'),
    ('hc', '고정 인력(개발·기획·영업)', '명', F_CNT,
     [4, 5, 6, 6, 6], [4, 4, 4, 4, 4],
     '1~3년 차 v5. 4~5년 차는 이사 건수가 SOM에서 멈춰 늘리지 않음. 흑자 조건은 일정 조율·업체 배정 자동화로 4명 유지(v5 흑자 조건 4). 0명은 쓰지 않음. 등급: 팀 추정'),
    ('man', '매니저 1명 월 처리 이사 건수: 사람만 할 때(AI 없이)', '건/월', F_CNT, 30, 20,
     'v5 기본값 20건(웨딩플래너 월 8~10건 인터뷰 1건에서 일정 조율만 맡는 경우로 늘림). 기본안 30건은 사용자 직접 수정값(2026-12-03 저장본, 재생성 때 옮김). 등급: 팀 추정. 측정: MVP 건당 시간(측정 1순위)'),
    ('ai', 'AI 자동 처리 비율(이사 1건 일 중 사람 손이 안 가는 몫)', '%', F_PCT,
     [1/3, 2/3, 5/6, 13/15, 8/9], [1/3, 2/3, 5/6, 13/15, 8/9],
     'AI가 일정 초안·변경 재조율·업체 요청 발송·알림·문의 1차 응대를 맡고, 사람은 예외 처리·업체 확정 전화·당일 문제만 맡음. '
     '33% → 67% → 83% → 87% → 89%로 두면 아래 실효 처리 건수가 30 → 60 → 120 → 150 → 180건(사용자 지시 2026-12-03 "AI로 인건비 줄이는 가정을 강하게"). '
     '수식에서 90%를 넘지 못하게 막음(자동화 100%·매니저 0명 금지). 등급: 팀 추정(근거 없음). 측정 필요: MVP에서 사람이 손댄 단계 비율·건당 시간'),
    ('pay', '1명 연 비용(부담 포함): 고정 인력 | 매니저', '원/년', F_CNT, (66000000, 27600000), (66000000, 27600000),
     'C칸 고정 인력 월 550만 원 × 12, D칸 매니저 월 230만 원 × 12(사용자 수정 2026-11-29). 등급: 팀 추정'),
    ('etc', '기타 고정비(서버·법무·사무·AI + 개발비 + 운송플랫폼 등록)', '원/년', F_CNT,
     [28000000, 34000000, 34000000, 34000000, 34000000], [28000000, 34000000, 34000000, 34000000, 34000000],
     '월 200만 원 × 12 + 1년 차 개발비 400만 원 + 2년 차부터 운송플랫폼 등록·이용요금 신고 대응 1,000만 원(화물법 제34조의5·6). 등급: 팀 추정'),
    ('varr', '변동비(정산·분쟁 충당·결제 수수료·알림, 매출 대비)', '%', F_PCT, 0.05, 0.05,
     'v5 3년 차 변동비 + PG ÷ 매출 = 약 5%. 등급: 가정. 측정: MVP 분쟁 건수·금액'),
]


def build_sheet(wb, name, sc, note):
    ws = wb.create_sheet(name)
    ws.sheet_view.showGridLines = False
    ws['A1'] = f'ROOMOVE 5년 BM 단순판: {name}'; ws['A1'].font = T
    ws['A2'] = ('노란 칸만 바꾸면 아래 5년 손익이 바로 바뀝니다. 금액 가정은 원, 손익표는 억 원. 모든 값은 당사 추정이며 MVP 결과로 다시 산정. '
                + note)
    ws['A2'].font = G; ws['A2'].alignment = WRAP
    ws.merge_cells('A2:H2'); ws.row_dimensions[2].height = 30
    widths = {'A': 50, 'B': 8, 'C': 12, 'D': 12, 'E': 12, 'F': 12, 'G': 12, 'H': 95}
    for k, v in widths.items():
        ws.column_dimensions[k].width = v

    def head(r, first):
        for i, v in enumerate([first, '단위', '1년 차', '2년 차', '3년 차', '4년 차', '5년 차', '근거(등급)·측정 방법' if r == 4 else '읽는 법']):
            c = ws.cell(row=r, column=1 + i, value=v); c.fill = HDR; c.font = W; c.border = BOX
            c.alignment = Alignment(horizontal='center', vertical='center')

    head(4, '1. 가정(노란 칸)')
    R = {}
    r = 5
    for key, lab, unit, fmt, a, b, src in INPUTS:
        v = a if sc == 'A' else b
        ws.cell(row=r, column=1, value=lab).alignment = WRAP
        ws.cell(row=r, column=2, value=unit).font = G
        if isinstance(v, list):
            vals = v
        elif isinstance(v, tuple):
            vals = list(v)
        else:
            vals = [v]
        for i, x in enumerate(vals):
            c = ws.cell(row=r, column=3 + i, value=x); c.fill = YEL; c.font = BLUE; c.number_format = fmt; c.border = BOX
        if not isinstance(v, (list, tuple)):
            ws.cell(row=r, column=4, value='5년 공통').font = G
        s = ws.cell(row=r, column=8, value=src); s.alignment = WRAP; s.font = Font(size=9)
        ws.row_dimensions[r].height = 48
        R[key] = r
        r += 1

    def inp(key, col):
        """가정 칸 참조: 연도별이면 그 열, 공통이면 $C. cap(계산 줄)은 연도별"""
        if key == 'cap':
            return f'{col}{R[key]}'
        v = INPUTS[[i[0] for i in INPUTS].index(key)][4]
        return f'{col}{R[key]}' if isinstance(v, list) else f'$C${R[key]}'

    # 계산 줄: 매니저 1명 실효 월 처리 건수 = 사람만 ÷ (1 − AI 비율, 90% 상한)
    ws.cell(row=r, column=1, value='→ 매니저 1명 실효 월 처리 이사 건수(계산, 노란 칸 아님)').alignment = WRAP
    ws.cell(row=r, column=2, value='건/월').font = G
    for i, col in enumerate(YC):
        c = ws.cell(row=r, column=3 + i, value=f'={inp("man", col)}/(1-MIN({inp("ai", col)},0.9))')
        c.number_format = F_CNT; c.border = BOX; c.font = B
    ws.cell(row=r, column=8, value='사람만 할 때 건수 ÷ (1 − AI 자동 처리 비율). AI 비율은 90%에서 막음. '
            '매니저 수 = 이사 건수 ÷ (이 값 × 12), 최소 1명. 고정 인력(개발·기획·영업)은 이 값과 무관').font = Font(size=9)
    ws.cell(row=r, column=8).alignment = WRAP
    ws.row_dimensions[r].height = 36
    R['cap'] = r
    r += 1

    r += 1
    head(r, '2. 5년 손익(억 원)'); r += 1
    P = {}

    def row(key, lab, fn, fmt=F_EOK, style='', note=''):
        nonlocal r
        P[key] = r  # 자기 행 참조(지난해 열)를 위해 먼저 등록
        ws.cell(row=r, column=1, value=lab)
        ws.cell(row=r, column=2, value='억원' if fmt == F_EOK else ('%' if fmt == F_PCT else ('건' if fmt == F_CNT else ('명' if fmt.startswith('0.0') else '원')))).font = G
        for y in range(1, 6):
            col = YC[y - 1]
            f = fn(y, col)
            c = ws.cell(row=r, column=2 + y, value=f); c.number_format = fmt
        ws.cell(row=r, column=8, value=note).font = G
        for cc in range(1, 8):
            cell = ws.cell(row=r, column=cc)
            if 'b' in style: cell.font = B
            if 'top' in style: cell.border = TOP
            if 'key' in style: cell.fill = KEY
        if 'i' in style:
            ws.cell(row=r, column=1).alignment = Alignment(indent=1)
        P[key] = r
        r += 1

    def sec(lab):
        nonlocal r
        ws.cell(row=r, column=1, value=lab).font = B
        for cc in range(1, 9): ws.cell(row=r, column=cc).fill = SEC
        r += 1

    prev = lambda col: YC[YC.index(col) - 1]
    E = 100000000
    rpp_all = lambda c: f'({inp("rpp", c)}+{inp("cs_use", c)}*{inp("cs_price", c)})'
    sec('고객 수')
    row('mv', '이사 건수(전체)', lambda y, c: f'={inp("mv", c)}', F_CNT, 'i')
    row('re', '그중 다음 이사 재이용(2년 전 이사 고객 × 재이용률)', lambda y, c: '=0' if y < 3 else f'={YC[y - 3]}{P["mv"]}*{inp("reuse", c)}', F_CNT, 'i', '확보비 0. 2년 만기 한 번만 셈')
    row('new', '그중 신규 이사', lambda y, c: f'={c}{P["mv"]}-{c}{P["re"]}', F_CNT, 'i')
    row('cum', '지난해까지 신규 이사 고객(누적)', lambda y, c: '=0' if y == 1 else f'={prev(c)}{P["cum"]}+{prev(c)}{P["new"]}', F_CNT, 'i', '커머스 재구매의 바탕')
    row('mg', '관리 고객(연말)', lambda y, c: (f'={c}{P["new"]}*{inp("conv", c)}' if y == 1 else f'={prev(c)}{P["mg"]}*{inp("ret", c)}+{c}{P["new"]}*{inp("conv", c)}'), F_CNT, 'i',
        '지난해 관리 고객 × 유지율 + 올해 신규 이사 × 연결률(코호트 누적)')
    row('mgr', '매니저 수(환산 인원)', lambda y, c: f'=MAX(1,{c}{P["mv"]}/({inp("cap", c)}*12))', '0.0;[Red]-0.0', 'i',
        '이사 건수 ÷ (실효 월 처리 건수 × 12), 최소 1명. 예외 처리·업체 확정 전화는 사람이 함')
    sec('매출')
    row('r1a', '①-a 이사 일정 조율: 업체에게 받는 돈(신규 이사)', lambda y, c: f'={c}{P["new"]}*{inp("rpp", c)}/{E}', style='i', note='신규 이사 × ①-a 1건. 청소·에어컨·부분 시공 연결 수수료 + 인터넷 + 이사 업체 월 구독')
    row('r1b', "①-b 이사 일정 조율: 고객 이용료('변경까지 맡기기')", lambda y, c: f'={c}{P["new"]}*{inp("cs_use", c)}*{inp("cs_price", c)}/{E}', style='i', note='신규 이사 × 이용률 × 1건 금액. 법적 회색(국토부 질의 필요). 재이용 고객 몫은 ④에 포함')
    row('r2', '② 사는 동안 관리(세척·필터·방역·점검)', lambda y, c: (f'={c}{P["mg"]}/2*{inp("mgy", c)}/{E}' if y == 1 else f'=({prev(c)}{P["mg"]}+{c}{P["mg"]})/2*{inp("mgy", c)}/{E}'), style='i', note='관리 고객 연평균 × 1가구 연 매출')
    row('r3a', '③ 가구·가전 커머스 제휴: 이사한 해 첫 주문', lambda y, c: f'={c}{P["mv"]}*{inp("com1", c)}/{E}', style='i', note='2년 차부터')
    row('r3b', '③ 가구·가전 커머스 제휴: 지난 고객 재구매', lambda y, c: f'={c}{P["cum"]}*{inp("com2", c)}/{E}', style='i')
    row('r4', '④ 다음 이사 재이용', lambda y, c: f'={c}{P["re"]}*{rpp_all(c)}/{E}', style='i', note='3년 차부터. 확보비 없이 이사 1건 매출(①-a + ①-b)')
    row('r5', '⑤ 다음 집 매물: 중개사 월 정액 광고·제휴료', lambda y, c: f'={inp("lst_n", c)}*{inp("lst_p", c)}*12/{E}', style='i', note='제휴 중개사 수 × 월 정액 × 12. 연결·성사와 무관')
    row('rev', '매출 합계', lambda y, c: f'=SUM({c}{P["r1a"]}:{c}{P["r5"]})', style='b top key')
    sec('비용')
    row('c_cac', '고객 확보비(광고·제휴, 신규 이사만)', lambda y, c: f'={c}{P["new"]}*{inp("cac", c)}/{E}', style='i')
    row('c_mg', '매니저 인건비', lambda y, c: f'={c}{P["mgr"]}*$D${R["pay"]}/{E}', style='i', note='매니저 수 × 1명 연 비용')
    row('c_hc', '고정 인건비', lambda y, c: f'={inp("hc", c)}*$C${R["pay"]}/{E}', style='i', note='인원 × 1명 연 비용')
    row('c_etc', '기타 고정비', lambda y, c: f'={inp("etc", c)}/{E}', style='i')
    row('c_var', '변동비', lambda y, c: f'={c}{P["rev"]}*{inp("varr", c)}', style='i')
    row('cost', '비용 합계', lambda y, c: f'=SUM({c}{P["c_cac"]}:{c}{P["c_var"]})', style='b top')
    row('op', '영업손익', lambda y, c: f'={c}{P["rev"]}-{c}{P["cost"]}', style='b top key')
    row('opm', '영업이익률', lambda y, c: f'=IFERROR({c}{P["op"]}/{c}{P["rev"]},0)', F_PCT, 'i')
    row('cumop', '누적 영업손익', lambda y, c: f'={c}{P["op"]}' if y == 1 else f'={prev(c)}{P["cumop"]}+{c}{P["op"]}', style='b', note='필요한 자금 규모의 하한')
    sec('단계별 매출 비중과 코호트 기여')
    for k, lab in (('r1', '① 이사 일정 조율'), ('r2', '② 사는 동안 관리'), ('r3', '③ 커머스 제휴'), ('r4', '④ 다음 이사 재이용'), ('r5', '⑤ 다음 집 매물')):
        num = (f'({{c}}{P["r3a"]}+{{c}}{P["r3b"]})' if k == 'r3' else f'({{c}}{P["r1a"]}+{{c}}{P["r1b"]})' if k == 'r1' else f'{{c}}{P[k]}')
        row('s_' + k, f'{lab} ÷ 매출', (lambda n: lambda y, c: f'=IFERROR({n.format(c=c)}/{c}{P["rev"]},0)')(num), F_PCT, 'i')
    row('s_r1b', "그중 ①-b 고객 이용료 ÷ 매출", lambda y, c: f'=IFERROR({c}{P["r1b"]}/{c}{P["rev"]},0)', F_PCT, 'i')
    row('old', '지난 이사 고객에게서 나온 매출(② + ③ 재구매 + ④ + ⑤)', lambda y, c: f'={c}{P["r2"]}+{c}{P["r3b"]}+{c}{P["r4"]}+{c}{P["r5"]}', style='b',
        note='코호트 기여: 그해 새로 데려오지 않은 고객이 낸 매출(⑤는 중개사가 내지만 지난 고객의 다음 이사로 생김). 확보비가 들지 않음')
    row('s_old', '반복매출 비중(위 ÷ 매출)', lambda y, c: f'=IFERROR({c}{P["old"]}/{c}{P["rev"]},0)', F_PCT, 'b')
    r += 1
    ws.cell(row=r, column=1, value='흑자 전환 연도(영업손익 > 0인 첫해)').font = B
    op = P['op']
    ws.cell(row=r, column=3, value=f'=IF(C{op}>0,"1년 차",IF(D{op}>0,"2년 차",IF(E{op}>0,"3년 차",IF(F{op}>0,"4년 차",IF(G{op}>0,"5년 차","5년 안에 없음")))))').font = Font(bold=True, color='C00000')
    P['flip'] = r; r += 1
    ws.cell(row=r, column=1, value='5년 누적 영업손익(억 원)').font = B
    c = ws.cell(row=r, column=3, value=f'=G{P["cumop"]}'); c.number_format = F_EOK; c.font = Font(bold=True, color='C00000')
    P['cum5'] = r; r += 2

    # 1가구 5년 계단(5년 차 가정 기준)
    for i, v in enumerate(['3. 1가구 5년 계단(5년 차 가정 기준, 원)', '단위', '매출', '공헌이익', '누적 공헌이익', '', '', '읽는 법']):
        cc = ws.cell(row=r, column=1 + i, value=v); cc.fill = HDR; cc.font = W; cc.border = BOX
    r += 1
    g = lambda k: inp(k, 'G')
    mgu = f'$D${R["pay"]}/({g("cap")}*12)'
    rr = f'{g("ret")}'
    yrs = f'(0.5+(1+{rr})/2+({rr}+{rr}^2)/2+({rr}^2+{rr}^3)/2+({rr}^3+{rr}^4)/2)'
    steps = [
        ('① 이사 일정 조율(이사한 해)', f'={rpp_all("G")}', f'={rpp_all("G")}*(1-{g("varr")})-{mgu}', '이사 1건 매출(①-a 업체 + ①-b 고객 이용료) − 변동비 − 매니저비'),
        ('② + 사는 동안 관리(5년)', f'={g("conv")}*{g("mgy")}*{yrs}', None, '연결률 × 1가구 연 매출 × 5년간 유지된 햇수'),
        ('③ + 커머스(첫 주문 + 재구매 4년)', f'={g("com1")}+4*{g("com2")}', None, ''),
        ('④ + 다음 이사 재이용(2년 뒤 1번)', f'={g("reuse")}*{rpp_all("G")}', f'={g("reuse")}*({rpp_all("G")}*(1-{g("varr")})-{mgu})', '재이용률 × 이사 1건'),
            ]
    s0 = r
    for lab, fr, fc, nt in steps:
        ws.cell(row=r, column=1, value=lab).alignment = Alignment(indent=1)
        ws.cell(row=r, column=2, value='원').font = G
        c = ws.cell(row=r, column=3, value=fr); c.number_format = F_CNT
        c = ws.cell(row=r, column=4, value=fc if fc else f'=C{r}*(1-{g("varr")})'); c.number_format = F_CNT
        c = ws.cell(row=r, column=5, value=f'=SUM(D{s0}:D{r})'); c.number_format = F_CNT; c.font = B
        ws.cell(row=r, column=8, value=nt).font = G
        P['l' + lab[0]] = r
        r += 1
    ws.cell(row=r, column=1, value='신규 이사 1건 확보비').alignment = Alignment(indent=1)
    c = ws.cell(row=r, column=5, value=f'={g("cac")}'); c.number_format = F_CNT
    for cc in range(1, 6): ws.cell(row=r, column=cc).border = TOP
    P['l_cac'] = r; r += 1
    ws.cell(row=r, column=1, value='5년 누적 공헌이익 ÷ 확보비').font = B
    c = ws.cell(row=r, column=5, value=f'=IFERROR(E{r - 2}/E{r - 1},0)'); c.number_format = '0.00"배"'; c.font = B
    ws.cell(row=r, column=8, value='1배를 넘어야 데려온 고객이 5년 안에 확보비를 갚음. 광고·제휴 섞은 확보비 기준(채널별은 상세판 v5 코호트·LTV 시트)').font = G
    P['l_x'] = r
    ws.freeze_panes = 'C5'
    return P, R


def build(out):
    wb = Workbook()
    wb.remove(wb.active)
    P, R = build_sheet(wb, '기본안', 'A', '1~3년 차 매출은 상세판 v5 기본안과 같은 출발점(±0.06억). 확보비에서 중개사 건당 소개 대가를 빼서 3년 차 손익은 v5보다 약 0.2억 좋음. 매니저 사람만 처리 건수 30건은 사용자 직접 수정값.')
    build_sheet(wb, '흑자 조건', 'B', '기본안과 다른 칸: 이사 1건 매출(청소 수수료 20%·부분 시공 5%), 확보비(제휴 80%·광고 25%), 고정 인력 4명. 매니저 AI 자동 처리 비율은 기본안과 같음. 매니저 사람만 처리 건수는 20건(기본안은 사용자 수정 30건). 고객 이용료(①-b)는 기본안과 같음.')
    wb.save(out)
    print('saved', out)
    return P, R


if __name__ == '__main__':
    P, R = build(sys.argv[1])
    if len(sys.argv) > 2:
        import json
        json.dump({'P': P, 'R': R}, open(sys.argv[2], 'w', encoding='utf-8'), ensure_ascii=False)
