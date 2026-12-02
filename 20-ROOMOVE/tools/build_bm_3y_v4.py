# -*- coding: utf-8 -*-
"""ROOMOVE 3개년 BM 엑셀 v4 (2026-11-29, 2026-12-03 확정 논리로 갱신)

2026-12-03 갱신(사용자 확정 논리, 상위 탭 지시)
- 정체성: 집이 바뀔 때마다 대신 맞춰 주는 홈매니저. 지금은 이사 일정 자동 조율 + 새집 배치 시뮬레이션(6곳)
- 수익원: ① 업체 연결 수수료(청소·에어컨·인테리어 부분 시공 + 관리 연결, 업체 일이 끝난 뒤 건당) ② 소비자 '일정 전체 관리 이용료'(시험가 2만 원)
  ③ 인터넷 설치·가입 연결 ④ 업체 월 멤버십(관리·이사 업체, 2년 차부터, 도구·노출 이용료) ⑤ 커머스 제휴(2년 차부터, 작게). 보험·매물·고객 멤버십 0
- 법적 제약(과금 법적 범위 2026-12-03): 이사 업체 건당 과금(정액 6만 원 포함) 삭제 → 이사 업체 월 구독. 운송플랫폼 등록·신고 비용 줄 추가
- 고객 확보비를 광고 유입 / 제휴 유입으로 나눔. 시나리오는 기본안 / 흑자 조건
- 확장 축 스위치(커머스 중심 vs 정기 서비스 중심)와 정기 청소는 뺌(정기 청소 1회 공헌이익 0원 안팎, 확장 단계별 흑자 구조 2026-12-03)
- 사용자 직접 수정 16칸 대조: 회원가입→공간 계획 30%, 유료 광고 비중 50%, 월 고정비 200만 원, 제휴처 이용료 아니오는 처음 값으로 옮김.
  고정 인력 0명·자동화율 100%는 '인건비 0명·자동화 100% 금지' 원칙(2026-12-03)에 따라 옮기지 않음
- 민감도: tools/bm_v4_sensitivity.py가 엑셀로 계산한 값을 json으로 넘기면 '민감도' 시트와 큰 가정 표시에 씀

사용: python 20-ROOMOVE/tools/build_bm_3y_v4.py <출력 xlsx> [민감도 json] [이름표 json 출력]
"""
import json
import re
import sys
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

BLUE = Font(color='0000FF')
BLUE_B = Font(color='0000FF', bold=True)
BOLD = Font(bold=True)
TITLE = Font(bold=True, size=14)
GREY = Font(color='808080', size=9)
HDR_FILL = PatternFill('solid', fgColor='1F3864')
HDR_FONT = Font(bold=True, color='FFFFFF')
SEC_FILL = PatternFill('solid', fgColor='E7E6E6')
KEY_FILL = PatternFill('solid', fgColor='DDEBF7')
INPUT_FILL = PatternFill('solid', fgColor='F2F7FF')
SW_FILL = PatternFill('solid', fgColor='FFF2CC')
THIN = Side(style='thin', color='BFBFBF')
BOX = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
WRAP = Alignment(wrap_text=True, vertical='top')
FMT = {'pct': '0.0%', 'won': '#,##0;[Red]-#,##0', 'cnt': '#,##0', 'dec': '0.0',
       'eok2': '#,##0.00"억";[Red]-#,##0.00"억"', 'txt': '@'}

R_PRICE = '수익모델·규제 검증 2026-11-25'
R_FIN = 'build_finance_model.py 기본 시나리오'
R_EXP = '확장 사업범위·수익모델 2026-11-29'
R_BLK = '확장 단계별 흑자 구조 2026-12-03'
R_REP = '반복매출 근거 2026-12-03'
R_TEAM = '팀 피드백 대응 근거 2026-12-03'
REG_DOC = '정기 홈서비스 근거 2026-11-29'

# ---------------- 결정 스위치
SWITCH = [
    ('sw_com', '2년 차부터 커머스를 입점 판매로 바꾸기', '아니오',
     '아니오(2026-12-03 확정): 커머스는 2년 차부터 제휴 수수료만(직매입·물류·결제 없음). 예: 연도별 "입점 판매 수수료율" 적용, 결제액 전체에 PG 수수료가 붙음'),
    ('sw_pfee', '제휴처(건설사·관리·중개)에서 월 이용료 받기', '아니오',
     '아니오(사용자 수정 2026-11-29, 반복매출 근거 2026-12-03과 같은 방향): Updater·MoveEasy·Just Move In 모두 제휴처 무료. 제휴처 확보비는 그대로 듦'),
    ('sw_auto', '해결 사례 데이터로 매니저 시간 줄이기(자동화율 적용)', '예',
     '아니오면 자동화율 0%(매니저 처리 건수가 늘지 않는 경우). 자동화율 100%는 쓰지 않음(2026-12-03 원칙)'),
]

# ---------------- 공통 가정 (한 값)
COMMON = [
    ('#', '① 트래픽·가입 전환'),
    ('v1', '첫 달 방문 수', '회/월', 'cnt', 3000, '팀 추정(근거 없음)', '근거 없음. 목업 페이지 방문 실측으로 확인'),
    ('vg', '방문 수 월 성장률', '%/월', 'pct', 0.08, '팀 추정(근거 없음)', '근거 없음. 참고: 짐싸 누적 이사 신청 매년 2배+, 청소연구소 초기 신규 고객 월 20%+(회사 발표, 경쟁사 초기 성장 경로 2026-11-29)'),
    ('vcap', '월 방문 수 상한', '회/월', 'cnt', 40000, '팀 추정(근거 없음)', '3년 차 고객이 덱 SOM 수준이 되도록 맞춘 값'),
    ('c1', '방문 → 회원가입', '%', 'pct', 0.06, '업체 자료(해외)', '랜딩페이지 방문 → 가입·신청 전환율 중앙값 6.6%, 전문 서비스(집수리 포함) 6.1%, 상위 25% 14.1% 이상(Unbounce 2024 벤치마크). 국내 O2O 수치는 못 찾음'),
    ('c2', '회원가입 → 이사 일정표 생성', '%', 'pct', 0.30, '팀 추정(근거 없음)', '사용자 수정(2026-11-29) 30%, 이전 값 40%. 국내·해외 공개 수치 못 찾음. MVP에서 측정'),
    ('c3', '이사 일정표 → 업체 예약 1곳 이상(거래 프로젝트)', '%', 'pct', 0.30, '팀 추정(근거 없음)', '숨고·짐싸·집닥 요청 → 계약 전환율 공개 수치 없음. 참고: 미국 HomeAdvisor·Angi 리드의 계약 전환 8~15%(업체 블로그, 신뢰도 낮음). MVP에서 측정'),
    ('cpc', '유료 방문 1회당 광고비', '원', 'won', 2000, '팀 추정(근거 없음)', '이사·입주 키워드 클릭당 단가 공개 수치 못 찾음. 네이버 검색광고 키워드 도구로 직접 조회 필요'),
    ('!', "광고 운영 원칙: 이사업체 핵심 키워드('포장이사·입주청소' 등) 상위 자리는 사지 않고, 준비형 키워드('이사 준비', '새집 가구 배치' 등)와 SNS로 모은다. "
          "상위 자리를 사면 클릭당 약 6,200원이 된다(클릭당 광고비 추정 2026-11-29)."),
    ('#', '② 수익원 ① 업체 연결 수수료(청소·에어컨: 허용, 인테리어 1,500만 원 미만: 조건부. 업체 일이 끝난 뒤 건당). 이사 업체 건당 과금은 화물법 제34조의7 위험이라 ④ 월 구독으로(과금 법적 범위 2026-12-03). 30평대 6곳 따로 예약 약 213만 원(' + R_TEAM + ')'),
    ('cl_use', '[이사] 입주청소 이용률', '%', 'pct', 0.70, '팀 추정(근거 없음)', '근거 없음. 참고: 헬로입주 "신축 입주자 입주청소 90% 이상"(업체 자체 주장, 표본 미공개)'),
    ('cl_gmv', '[이사] 입주청소 1건 거래액(32평)', '원', 'won', 350000, '업체 자료', R_TEAM + ' 3절 대표값 35만 원(숨고 32평 30만~38만)'),
    ('cl_take', '[이사] 입주청소 수수료율', '%', 'pct', 0.10, '가정', '청소 중개 20~35% 보도(2019)보다 낮게. 업체 인터뷰 필요'),
    ('pt_use', '[이사] 인테리어 부분 시공 이용률', '%', 'pct', 0.30, '팀 추정(근거 없음)', '근거 없음. 참고: 헬로입주 "줄눈 70% 이상"(업체 자체 주장)'),
    ('pt_gmv', '[이사] 부분 시공 1건 거래액', '원', 'won', 4000000, '팀 추정(근거 없음)', '근거 없음. 범위 200만(줄눈·탄성코트 묶음)~800만 원의 중간. 1,500만 원 미만 경미 공사'),
    ('pt_take', '부분 시공·보수 수수료율(이사·CARE 공통)', '%', 'pct', 0.03, '가정', '팀 초안 3%. 오늘의집은 정액 광고 월 20만~80만 원(2022)'),
    ('mv_use', '[이사] 이사 업체 연결 이용률', '%', 'pct', 0.70, '팀 추정(근거 없음)', '근거 없음. 거래액과 이사 업체 구독 업체 수 계산에만 씀(건당 과금 없음)'),
    ('mv_gmv', '[이사] 포장이사 1건 거래액(30평대)', '원', 'won', 1200000, '업체 자료', R_TEAM + ' 3절 대표값 120만 원(75만~200만). 거래액 계산에만 씀'),
    ('ac_use', '[이사] 에어컨 이전 설치 연결 이용률', '%', 'pct', 0.50, '팀 추정(근거 없음)', '근거 없음. 6곳 중 하나(' + R_TEAM + ' 3절). MVP에서 측정'),
    ('ac_gmv', '[이사] 에어컨 이전 설치 1건 거래액', '원', 'won', 300000, '업체 자료', R_TEAM + ' 3절 대표값 30만 원(사설 25만~28만, 삼성케어플러스 40.4만)'),
    ('ac_take', '[이사] 에어컨 설치 수수료율', '%', 'pct', 0.10, '가정', '입주청소 수수료율과 같게. 업체 인터뷰 필요'),
    ('leak', '직거래 이탈(서비스 수수료 중 못 받는 비율)', '%', 'pct', 0.10, '팀 추정(근거 없음)', '근거 없음. 숨고·크몽은 약관으로 직거래 제재(수익모델·규제 검증 6절)'),
    ('#', "③ 수익원 ② 소비자 '일정 전체 관리 이용료'(변경까지 맡기기). 일정표·스캔·추천은 무료. 이사 계약 확정은 소비자가 직접(화물법 대리 위험 피함, 조건부)"),
    ('cs_use', "[이사] '일정 전체 관리' 결제 비율(거래 프로젝트 중)", '%', 'pct', 0.20, '팀 추정(근거 없음)', '근거 없음. 국내 이사 일정 대행 유료 전환율 공개 수치 없음. MVP에서 결제 버튼 클릭·결제율로 측정'),
    ('cs_price', "[이사] '일정 전체 관리' 1건 이용료(시험가)", '원', 'won', 20000, '가정', '시험가 1만~3만 원의 중간(과금 법적 범위·소비자 과금 동향 2026-12-03). 비교: 30평대 변경 위약금 청소 하루 전 약 12만 원, 이사 당일 해제 약 24만 원. 국내외 30곳 중 소비자 기본 이용료 받는 곳 없음 → 결제 비율이 핵심 위험'),
    ('#', '④ 수익원 ③ 인터넷 설치·가입 연결(통신사 위탁 대리점·유치 사업자와 제휴, 1회, 조건부: 고객 정보 업체별 동의·경품 고시)'),
    ('net_use', '[이사] 인터넷 설치·가입 연결 이용률', '%', 'pct', 0.40, '팀 추정(근거 없음)', R_BLK + ' 1절 제안값. 기존 회선 "이전"은 수수료가 없을 수 있음(미확인)'),
    ('net_fee', '[이사] 인터넷 가입 연결 1건 몫', '원', 'won', 50000, '팀 추정(근거 약함)', R_BLK + ' 1절: 범위 0~10만 원. 유선 건당 수십만 원·IPTV 약 9만 원은 1회 지급 후 조기 해지 시 회수(공정위·언론, ' + R_REP + '). 플랫폼 몫은 미확인'),
    ('#', '⑤ 반복: 관리 연결 수수료(① 안, 1년 차 하반기부터) + 수익원 ④ 업체 월 멤버십(관리·이사 업체, 2년 차부터, 기본값). 멤버십은 도구·노출 이용료, 인증·가격 통제 안 묶음(가맹사업법)'),
    ('mg_conv', '[관리] 이사 고객 중 관리 연결을 쓰는 비율', '%', 'pct', 0.10, '팀 추정(근거 없음)', '범위 5~20%. 이사 고객이 다음 해 관리를 다시 맡기는 비율은 국내 실측 없음(' + R_REP + ' 5절). 입주 6개월 재문의율로 측정'),
    ('mg_first', '[관리] 첫 계절 관리가 입주한 해에 오는 비율', '%', 'pct', 0.50, '가정', '입주가 연중 고르게 있다고 보고 절반은 같은 해, 절반은 다음 해에 첫 관리'),
    ('mg_churn', '[관리] 관리 고객 월 이탈률', '%/월', 'pct', 0.02, '공시(해외)', '범위 1.5~3%. Frontdoor 유지율 약 79% → 월 약 2%. 단 부동산 거래 채널 고객 첫해 갱신 29%(' + R_REP + ' 1절 D)라 더 나쁠 수 있음'),
    ('mg_price', '[관리] 관리 1회 평균 거래액', '원', 'won', 63600, '업체 자료 + 팀 계산', '(에어컨 세척 10만 원 × 2대 + 세탁기 세척 12만 원 × 0.5회 + 방역 3만 원 × 3회) ÷ 5.5회. ' + REG_DOC + ' 1·7절'),
    ('mg_freq', '[관리] 관리 고객 1명 연 이용 횟수', '회/년', 'dec', 5.5, '팀 추정', '에어컨 연 1회 × 2대 + 세탁기 2년에 1회 + 방역 연 3회. ' + REG_DOC + ' 7절'),
    ('mg_take', '[관리] 관리 연결 수수료율(건당, 업체가 냄)', '%', 'pct', 0.10, '팀 추정(근거 없음)', '범위 5~15%. 입주청소 수수료율과 같게. 청소·세척 업체 건당 수수료는 허용(과금 법적 범위 3절)'),
    ('mg_leak', '[관리] 직거래 이탈(우리를 거치지 않는 비율)', '%', 'pct', 0.10, '팀 추정(근거 없음)', '공통 직거래 이탈과 같은 10%'),
    ('mb_start', '[멤버십] 업체 월 멤버십 시작 연차', '년 차', 'cnt', 2, '기본값(상위 탭 제안 중)', '관리 연결 수수료는 1년 차 하반기부터, 업체 월 멤버십(관리·이사 업체)은 2년 차부터. 사용자 확정 전 기본값'),
    ('mb_price', '[멤버십] 관리 업체 1곳 월 멤버십(도구·노출 이용료)', '원/월', 'won', 99000, '언론(참고)', '숨고 고수 성장 플랜 월 9만 9,900원 → 19만 9,000원(2026-11 인상, SBS Biz). 초기 일감이 적어 인상 전 값 수준'),
    ('mb_cases', '[멤버십] 관리 업체 1곳이 우리에게서 받는 관리 건수(연)', '건/년', 'cnt', 240, '가정', '월 20건 × 6.36만 원 = 월 거래 약 127만 원. 건당 수수료 10% + 멤버십 9.9만 원(약 8%) = 약 18%(청소 중개 15~22%와 비슷). 업체 수 = 관리 건수 ÷ 이 값'),
    ('mvs_price', '[멤버십] 이사 업체 1곳 월 구독(도구·노출 이용료, 계약 건수와 무관)', '원/월', 'won', 150000, '가정', '화물법 제34조의6 이용요금 신고 대상(2027-09-23 시행). 참고: 숨고 19.9만 원, 아정당 이사 건당 3만 원 후불(업체 자료), SmartMoving 월 399달러. 건수 연동 금지'),
    ('mvs_cases', '[멤버십] 이사 업체 1곳이 우리 고객에게서 받는 이사(연)', '건/년', 'cnt', 120, '가정', '월 10건. 구독 업체 수 = 이사 업체 연결 건수 ÷ 이 값(공급 규모 추정용, 요금은 건수와 무관)'),
    ('#', '⑥ 수익원 ⑤ 커머스 제휴(2년 차부터, 1년 차 0. 사용자 확정 2026-12-03)'),
    ('com_start', '[커머스] 시작 연차', '년 차', 'cnt', 2, '사용자 확정', '2026-12-03: 관리 연결·업체 멤버십이 먼저, 커머스는 2년 차에 제휴로만(직매입·물류 없음)'),
    ('buy', '[커머스] 이사 고객 중 연결 주문하는 비율', '%', 'pct', 0.40, '가정', '측정 필요(MVP 실거래). 미국 이사 1년 안 가구·장식 구매 47%(Porch 설문)'),
    ('aff_take', '커머스 제휴 수수료율', '%', 'pct', 0.03, '업체 자료', '아마존 제휴 가구·주거 3%(공식 수수료표). 국내 제휴형 수수료율 공개값 없음(커머스 대 반복매출 2026-12-03)'),
    ('#', '⑦ CARE(욕실·설비 보수, 3년 차) · 재구매'),
    ('care_gmv', '[CARE] 욕실·설비 보수 1건 거래액', '원', 'won', 4800000, '업체 자료(신뢰도 낮음)', '욕실 리모델링 사례 407.7만 원(블로그), 계산기 중간값 565만 원. 1,500만 원 미만'),
    ('care_load', '[CARE] 매니저 부하(이사 1건=1)', '배', 'dec', 0.8, '가정', '전문가 현장 진단·자재·시공 일정 조율'),
    ('reuse', '거주 중 프로젝트 중 기존 고객 재이용 비중', '%', 'pct', 0.5, '가정', '나머지는 신규 고객이라 자체 유입 1건 광고비만큼 듦'),
    ('rb_rate', '[재구매] 지난해까지 이사 고객 중 한 해에 다시 사는 비율', '%', 'pct', 0.2, '가정', '국내 근거 없음. 커머스 시작 연차부터'),
    ('rb_basket', '[재구매] 1회 구매 목록', '원', 'won', 740000, '가정', '덱 19장 공간별 구매 목록 예시(책상·수납장·조명)'),
    ('act_m', '[MAU] 신규 회원이 활발히 쓰는 기간', '개월', 'dec', 3, '가정', '이사 1~3개월 전 계획 → 입주 후 배송·설치'),
    ('mau_rate', '[MAU] 기존 회원 월 활성률', '%', 'pct', 0.07, '업계 비교', '오늘의집 약 11%, Thumbtack 약 4%의 중간. 참고용'),
    ('#', '⑧ 고객 확보: 제휴 채널(중개사·관리회사·건설사)'),
    ('p_fee', '제휴처 월 이용료(스위치 예일 때)', '원/월', 'won', 300000, '가정', '해외 사례는 모두 무료(' + R_REP + ' 1절 H). 스위치 아니오가 처음 값'),
    ('p_cac', '제휴처 1곳 확보비(영업·교육)', '원', 'won', 1000000, '팀 추정(근거 없음)', '근거 없음'),
    ('p_ref', '제휴 유입 이사 1건당 제휴처에 주는 소개 대가', '원/건', 'won', 10000, '팀 추정(근거 없음)', '쿠폰·판촉물 수준. 중개사에 현금 대가는 공인중개사법 검토 필요. Updater는 제휴처에 무료 도구로 보상'),
    ('p_act', '제휴처 연중 평균 가동 비율', '%', 'pct', 0.5, '가정', '연중 순차 확보 가정'),
    ('#', '⑨ 운영 비용(인건비 포함)'),
    ('mg_cost', '매니저 1명 월 비용(부담 포함)', '원/월', 'won', 2300000, '가정', '사용자 수정(2026-11-29) 230만 원. 이전 값: 급여 350만 원 × 1.2 = 420만 원'),
    ('mg_load', '[관리] 관리 1회 매니저 부하(이사 1건=1)', '배', 'dec', 0.05, '팀 추정(근거 없음)', '알림·업체 배정은 자동, 예외만 매니저'),
    ('var_rate', '정산·분쟁 충당(매출 대비)', '%', 'pct', 0.02, '가정', '근거 없음, MVP에서 분쟁 건수·금액 측정'),
    ('var_case', '프로젝트 1건 운영 변동비(알림톡·통화)', '원', 'won', 3000, '팀 추정(근거 없음)', '근거 없음'),
    ('var_mg', '관리 1회 운영 변동비(알림톡)', '원', 'won', 500, '팀 추정(근거 없음)', '알림톡 몇 건 수준'),
    ('hc_cost', '고정 인력 1명 월 비용(부담 포함)', '원/월', 'won', 5500000, '팀 추정(근거 없음)', '근거 없음'),
    ('plat_reg', '운송플랫폼 등록·이용요금 신고 대응(연)', '원/년', 'won', 10000000, '팀 추정(근거 없음)', '화물법 제34조의5·6: 이사 앱은 운송플랫폼 등록·이용요금 신고 대상. 하위법령 미확정, 법무·보안 기준 대응 비용. 2년 차부터'),
    ('etc', '서버,법무,사무,AI구독 등 월 고정비', '원/월', 'won', 2000000, '팀 추정(근거 없음)', '사용자 수정(2026-11-29) 200만 원, 이전 값 400만 원'),
    ('dev', '초기 개발비(1년차 한 번)', '원', 'won', 4000000, '가정', '사용자 수정(2026-11-29) 400만 원. 이전 값 7,000만 원(팀 추정)'),
    ('#', '⑩ 시장 규모(점유율 계산용)'),
    ('mkt_moves', '연간 이사 가구', '가구', 'cnt', 3510000, '추정', '일반가구 2,249.5만 × 현재 집 거주 2년 이내 31.2% ÷ 2(덱 28장)'),
    ('mkt_target', '타깃 가구(연)', '가구', 'cnt', 351000, '가정', '이사 가구 × 타깃 조건 10%(덱 28장 SAM)'),
    ('som', '덱 SOM(타깃 가구 대비)', '%', 'pct', 0.01, '가정', '덱 28장: 타깃 가구의 1%'),
    ('#', '⑪ PG 결제 수수료(소비자 유료·멤버십·입점 판매 결제액 구간에 따라 자동 적용)'),
    ('pgt1', 'PG 구간 경계 1: 영세(이하)', '원/년', 'won', 300000000, '공식 자료', '금융위 영세가맹점 기준 연 카드매출 3억 원 이하'),
    ('pgt2', 'PG 구간 경계 2: 중소1(이하)', '원/년', 'won', 500000000, '공식 자료', '3억 초과~5억 이하'),
    ('pgt3', 'PG 구간 경계 3: 중소2(이하)', '원/년', 'won', 1000000000, '공식 자료', '5억 초과~10억 이하'),
    ('pgt4', 'PG 구간 경계 4: 중소3(이하)', '원/년', 'won', 3000000000, '공식 자료', '10억 초과~30억 이하. 넘으면 일반'),
    ('pg1', 'PG 수수료율: 영세(경계 1 이하)', '%', 'pct', 0.0177, '업체 자료', '네이버 스마트스토어 신용카드 결제수수료 구간(2025-10, VAT 별도, 2차 자료). PG사 견적으로 확인'),
    ('pg2', 'PG 수수료율: 중소1', '%', 'pct', 0.0233, '업체 자료', '같은 자료'),
    ('pg3', 'PG 수수료율: 중소2', '%', 'pct', 0.0248, '업체 자료', '같은 자료'),
    ('pg4', 'PG 수수료율: 중소3', '%', 'pct', 0.0273, '업체 자료', '같은 자료'),
    ('pg5', 'PG 수수료율: 일반(경계 4 초과)', '%', 'pct', 0.033, '업체 자료', '같은 자료'),
]

# ---------------- 연도별 가정: (키, 항목, 단위, fmt, 기본안[3], 흑자 조건[3], 근거)
YEARLY = [
    ('ramp', '자체 유입 가동 비율(1년 차 상반기 MVP)', '%', 'pct', [0.5, 1, 1], [0.5, 1, 1], '1단계: MVP 10~15가구 후 출시'),
    ('pshare', '제휴 채널 유입 비중(이사 프로젝트 중)', '%', 'pct', [0, 0.3, 0.5], [0, 0.4, 0.8],
     '흑자 조건 1. 기본안은 v4 그대로. 확정 제휴 없음, 중개사·관리회사·건설사 3~5곳 실제 제안으로 측정'),
    ('partners', '제휴처 수(연중 평균)', '곳', 'cnt', [0, 6, 24], [0, 10, 96], '흑자 조건은 제휴처 1곳당 연 이사 80건(기본안 3년 차와 같은 값)을 유지하도록 늘림'),
    ('paid', '자체 유입 중 유료 광고 비중', '%', 'pct', [0.5, 0.5, 0.5], [0.5, 0.4, 0.25],
     '흑자 조건 2(자체 유입 1건 확보비 절반). 기본 50%는 사용자 수정(2026-11-29, 이전 70%). Angi 서비스 요청의 약 1/3 직접 유입, 약 56% 유료 광고 등(2026년 3분기 실적발표). 25%는 준비형 키워드·SNS·입주 커뮤니티로 자연 유입을 늘린 경우(근거 없음, 채널별 유입 기록으로 측정)'),
    ('mgcap', '매니저 1명 월 처리 건수(자동화 0% 기준)', '건/월', 'cnt', [20, 20, 20], [20, 30, 48],
     '흑자 조건 3. 자동화율(3년 차 40%)을 더한 실효값: 기본 33건, 흑자 조건 80건. 근거는 웨딩플래너 월 8~10건(인터뷰 1건)뿐. 일정 자동 조율이 예외만 남기는지 MVP 건당 시간으로 측정 1순위'),
    ('auto', '자동화율(매니저 처리 건수 상승, 스위치 예일 때)', '%', 'pct', [0, 0.2, 0.4], [0, 0.2, 0.4], '해결 사례 축적 → 일정 조율 시간 감소(가설). 100%는 쓰지 않음'),
    ('care_ratio', 'CARE 프로젝트(이사 프로젝트 대비)', '%', 'pct', [0, 0, 0.1], [0, 0, 0.1], '3단계. 수요는 가정'),
    ('basket', '[커머스] 연결 주문 금액(주문 가구 1곳)', '원', 'won', [740000] * 3, [740000] * 3,
     '덱 19장 예시 74만 원. 커머스는 작게(2026-12-03 확정), 300만 원 확대 가정은 뺌'),
    ('ctake', '입점 판매 수수료율(스위치 예일 때)', '%', 'pct', [0.03, 0.06, 0.10], [0.03, 0.06, 0.10], '스위치 아니오(처음 값)면 쓰지 않음'),
    ('hc', '고정 인력(개발·기획·영업)', '명', 'cnt', [4, 5, 6], [4, 5, 6], '팀 추정(근거 없음). 0명은 쓰지 않음(2026-12-03 원칙). 사용자가 저장본에서 0명으로 둔 값은 옮기지 않음'),
]

# 큰 가정 표시: 민감도 json(bm_v4_sensitivity.py)이 있으면 그 값으로 채움
BIG_FILL = PatternFill('solid', fgColor='E4DFEC')
BIG_FONT = Font(bold=True, color='5B2C83')
BIG = {}
BIG_HDR = '민감도(±20%일 때 3년 차 영업이익 ±억, 기본안)'

COLS = {'A': ['C', 'D', 'E'], 'B': ['F', 'G', 'H']}
SC_LABEL = ['기본 1년 차', '기본 2년 차', '기본 3년 차', '흑자 조건 1년 차', '흑자 조건 2년 차', '흑자 조건 3년 차']


def hdr(ws, r, vals, start=1):
    for i, v in enumerate(vals):
        c = ws.cell(row=r, column=start + i, value=v)
        c.fill, c.font, c.border = HDR_FILL, HDR_FONT, BOX
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)


F_EOK = '#,##0.0;(#,##0.0);"-"'
F_EOK2 = '#,##0.00;(#,##0.00);"-"'
F_PCT = '0.0%;(0.0%);"-"'
F_CNT = '#,##0;(#,##0);"-"'
YEARS = ['1년 차E', '2년 차E', '3년 차E']
TOPLINE = Border(top=Side(style='thin', color='000000'))
HDRLINE = Border(bottom=Side(style='medium', color='000000'))
SECFILL = PatternFill('solid', fgColor='F2F2F2')
ITAL = Font(italic=True, color='595959')
SC_B = '흑자 조건'


def report_sheets(wb, R, N, SENS):
    """계산 엔진에서 선택 시나리오만 뽑아 주식 리포트식 추정 표로 보여 줌"""
    from openpyxl.chart.series import SeriesLabel
    from openpyxl.workbook.defined_name import DefinedName
    eng_ws = wb['계산']
    eng_ws['J1'] = '시나리오 목록'; eng_ws['K1'] = '기본'; eng_ws['K2'] = SC_B
    eng_ws['J4'] = '선택 번호(드롭다운 연결)'; eng_ws['K4'] = 1
    eng_ws['J5'] = '선택 시나리오(이름: 시나리오)'; eng_ws['K5'] = '=IF($K$4=2,$K$2,$K$1)'
    eng_ws['J6'] = '1억(이름: 억)'; eng_ws['K6'] = 100000000
    wb.defined_names['시나리오'] = DefinedName('시나리오', attr_text='계산!$K$5')
    wb.defined_names['억'] = DefinedName('억', attr_text='계산!$K$6')
    for a in ('J1', 'J4', 'J5', 'J6'): eng_ws[a].font = GREY

    def pk(key, y):
        a, b = 'CDE'[y - 1], 'FGH'[y - 1]
        return f'IF(시나리오="{SC_B}",계산!{b}{R[key]},계산!{a}{R[key]})'

    def eng(key, sc, y):
        col = 'CDEFGH'[(0 if sc == '기본' else 3) + y - 1]
        return f'계산!${col}${R[key]}'

    def sheet(name, title, unit_note):
        ws = wb.create_sheet(name)
        ws.sheet_view.showGridLines = False
        ws['A1'] = title; ws['A1'].font = TITLE
        ws['A2'] = unit_note; ws['A2'].font = GREY
        ws.column_dimensions['A'].width = 44
        ws.column_dimensions['B'].width = 8
        for col in 'CDE': ws.column_dimensions[col].width = 13
        ws.column_dimensions['F'].width = 60
        return ws

    def drop(ws):
        ws['E1'] = '시나리오 ▶'; ws['E1'].font = BOLD; ws['E1'].alignment = Alignment(horizontal='right')
        ws['F1'].fill = SW_FILL

    def head(ws, r, label):
        vals = [label, '단위'] + YEARS + ['비고']
        for i, v in enumerate(vals):
            c = ws.cell(row=r, column=1 + i, value=v)
            c.font = BOLD; c.border = HDRLINE
            c.alignment = Alignment(horizontal='left' if i in (0, 5) else 'right')

    def write(ws, r, spec):
        for item in spec:
            label, unit, kind = item[0], item[1], item[2]
            if kind == 'sec':
                ws.cell(row=r, column=1, value=label).font = BOLD
                for cc in range(1, 7): ws.cell(row=r, column=cc).fill = SECFILL
                r += 1
                continue
            _, _, _, fn, fmt, style, note = item
            st = style.split()
            ind = 2 if 'i2' in st else (1 if 'i1' in st else 0)
            ws.cell(row=r, column=1, value=label).alignment = Alignment(indent=ind)
            ws.cell(row=r, column=2, value=unit).font = GREY
            for y in (1, 2, 3):
                cell = ws.cell(row=r, column=2 + y, value=fn(y))
                cell.number_format = fmt
                cell.alignment = Alignment(horizontal='right')
            ws.cell(row=r, column=6, value=note).font = GREY
            for cc in range(1, 6):
                cell = ws.cell(row=r, column=cc)
                if 'b' in st: cell.font = BOLD
                if 'it' in st: cell.font = ITAL
                if 'top' in st: cell.border = TOPLINE
            r += 1
        return r

    E = lambda k: (lambda y: f'={pk(k, y)}/억')
    N_ = lambda k: (lambda y: f'={pk(k, y)}')

    def yoy(k):
        return lambda y: None if y == 1 else f'=IFERROR({pk(k, y)}/{pk(k, y - 1)}-1,"n/a")'

    def ratio(a, b):
        return lambda y: f'=IFERROR({pk(a, y)}/{pk(b, y)},0)'

    cogs_k = ['mgc', 'pg', 'var']
    sga_k = ['ads', 'lvcac', 'pcac', 'pref', 'fix']
    S = lambda ks, y: '+'.join(pk(k, y) for k in ks)
    cogs = lambda y: f'=({S(cogs_k, y)})/억'
    gp = lambda y: f'=({pk("rev", y)}-({S(cogs_k, y)}))/억'
    sga = lambda y: f'=({S(sga_k, y)})/억'

    # ---------------- 손익계산서
    ws = sheet('손익계산서', 'ROOMOVE 추정 손익계산서',
               '(단위: 억원, %) 음수는 괄호. 시나리오는 오른쪽 위 드롭다운(기본 / 흑자 조건). 모든 값은 당사 추정이며 MVP 결과로 다시 산정')
    drop(ws)
    head(ws, 4, '(억원)')
    spec = [
        ('매출액', '억원', 'row', E('rev'), F_EOK2, 'b', '수수료·이용료만 매출(순액). 보험·매물 0'),
        ('  YoY', '%', 'row', yoy('rev'), F_PCT, 'it', ''),
        ('① 업체 연결 수수료', '억원', 'row', E('r_fee'), F_EOK2, 'i1', '업체 일이 끝난 뒤 업체가 냄'),
        ('이사(청소·인테리어 부분 시공·에어컨 설치)', '억원', 'row', E('r_svc'), F_EOK2, 'i2', '이사 업체 건당 과금 없음(화물법 제34조의7)'),
        ('관리 연결(세척·방역·점검, 반복)', '억원', 'row', E('r_mgf'), F_EOK2, 'i2', '1년 차 하반기부터'),
        ('CARE 보수 공사(3년 차)', '억원', 'row', E('r_care'), F_EOK2, 'i2', ''),
        ("② 소비자 '일정 전체 관리 이용료'", '억원', 'row', E('r_cs'), F_EOK2, 'i1', f'="결제 비율 "&TEXT({N["cs_use"]},"0%")&" × "&TEXT({N["cs_price"]},"#,##0")&"원(시험가, 가정). 일정표·스캔·추천은 무료"'),
        ('③ 인터넷 설치·가입 연결', '억원', 'row', E('r_net'), F_EOK2, 'i1', '통신사·렌탈사가 냄, 1회'),
        ('④ 업체 월 멤버십(반복, 2년 차부터)', '억원', 'row', E('r_mem'), F_EOK2, 'i1', '도구·노출 이용료. 인증·가격 통제 안 묶음'),
        ('관리 업체', '억원', 'row', E('r_mbm'), F_EOK2, 'i2', ''),
        ('이사 업체 구독', '억원', 'row', E('r_mbv'), F_EOK2, 'i2', '계약 건수와 무관한 월 요금(이용요금 신고)'),
        ('⑤ 커머스 제휴 수수료', '억원', 'row', E('r_comt'), F_EOK2, 'i1', '2년 차부터, 판매자가 냄(직매입·물류 없음)'),
        ('제휴처 이용료(B2B)', '억원', 'row', E('r_p'), F_EOK2, 'i1', '스위치 아니오면 0(해외 사례 모두 무료)'),
        ('매출원가', '억원', 'row', cogs, F_EOK2, 'b top', '매니저 인건비 + PG 결제 수수료 + 정산·분쟁 충당·건당 운영비'),
        ('매니저 인건비', '억원', 'row', E('mgc'), F_EOK2, 'i1', '일정 변경·예외 처리 담당'),
        ('PG 결제 수수료', '억원', 'row', E('pg'), F_EOK2, 'i1', "소비자 '변경까지 맡기기'·멤버십 결제액에만(업체 연결은 업체 직접 결제)"),
        ('정산·분쟁 충당·건당 운영비', '억원', 'row', E('var'), F_EOK2, 'i1', ''),
        ('매출총이익', '억원', 'row', gp, F_EOK2, 'b top', ''),
        ('  GPM', '%', 'row', lambda y: f'=IFERROR(({pk("rev", y)}-({S(cogs_k, y)}))/{pk("rev", y)},0)', F_PCT, 'it', ''),
        ('판관비', '억원', 'row', sga, F_EOK2, 'b top', ''),
        ('광고선전비(자체 유입)', '억원', 'row', lambda y: f'=({pk("ads", y)}+{pk("lvcac", y)})/억', F_EOK2, 'i1', ''),
        ('제휴 채널 확보비(제휴처 확보 + 소개 대가)', '억원', 'row', lambda y: f'=({pk("pcac", y)}+{pk("pref", y)})/억', F_EOK2, 'i1', ''),
        ('고정 인건비', '억원', 'row', E('f_hc'), F_EOK2, 'i1', f'=TEXT({pk("hc_n", 3)},"0")&"명(3년 차), 1명 월 "&TEXT({N["hc_cost"]},"#,##0")&"원"'),
        ('서버·법무·사무·AI', '억원', 'row', E('f_etc'), F_EOK2, 'i1', ''),
        ('초기 개발비', '억원', 'row', E('f_dev'), F_EOK2, 'i1', '1년 차 한 번'),
        ('운송플랫폼 등록·신고 대응', '억원', 'row', E('f_reg'), F_EOK2, 'i1', '화물법 제34조의5·6, 2년 차부터'),
        ('영업이익', '억원', 'row', E('op'), F_EOK2, 'b top', ''),
        ('  OPM', '%', 'row', ratio('op', 'rev'), F_PCT, 'it', ''),
        ('누적 영업손익', '억원', 'row', E('cum'), F_EOK2, 'b top', '3년간 필요한 자금 규모의 하한'),
        ('비용·매출 비율', '', 'sec'),
        ('광고선전비 ÷ 매출', '%', 'row', lambda y: f'=IFERROR(({pk("ads", y)}+{pk("lvcac", y)})/{pk("rev", y)},0)', F_PCT, '', '숨고 2025년 32%(DART)'),
        ('인건비(매니저 + 고정) ÷ 매출', '%', 'row', lambda y: f'=IFERROR(({pk("mgc", y)}+{pk("f_hc", y)})/{pk("rev", y)},0)', F_PCT, '', ''),
        ('반복매출(관리 연결 + 업체 멤버십) ÷ 매출', '%', 'row', ratio('r_rec', 'rev'), F_PCT, '', ''),
        ('커머스 ÷ 매출', '%', 'row', ratio('r_comt', 'rev'), F_PCT, '', '작게(2026-12-03 확정)'),
    ]
    write(ws, 5, spec)
    ws.freeze_panes = 'C5'

    # ---------------- 지표값
    ws = sheet('지표값', 'ROOMOVE 핵심 지표(KPI)', '시나리오는 오른쪽 위 드롭다운에서 선택')
    drop(ws)
    head(ws, 4, '')
    spec = [
        ('트래픽·회원', '', 'sec'),
        ('방문 수(연)', '회', 'row', N_('visits'), F_CNT, '', f'="첫 달 "&TEXT({N["v1"]},"#,##0")&"회, 월 "&TEXT({N["vg"]},"0%")&" 성장, 상한 "&TEXT({N["vcap"]},"#,##0")&"회"'),
        ('누적 회원(연말)', '명', 'row', N_('mem'), F_CNT, 'b', '자체 가입 + 제휴 채널 고객'),
        ('MAU(연평균)', '명', 'row', N_('mau'), F_CNT, '', ''),
        ('이사 거래', '', 'sec'),
        ('이사 프로젝트(업체 예약 1곳 이상)', '건', 'row', N_('mv'), F_CNT, 'b', '방문 × 가입 × 일정표 × 예약 전환 ÷ (1 − 제휴 비중)'),
        ('  YoY', '%', 'row', yoy('mv'), F_PCT, 'it', ''),
        ('그중 자체 유입(광고·자연)', '건', 'row', N_('own'), F_CNT, 'i1', ''),
        ('그중 제휴 채널', '건', 'row', N_('pmv'), F_CNT, 'i1', ''),
        ('제휴 채널 비중', '%', 'row', ratio('pmv', 'mv'), F_PCT, 'i1', ''),
        ('제휴처 1곳당 연 이사 건수', '건', 'row', N_('ppp'), F_CNT, 'i1', '진짜 검증 대상(흑자 구조 4절)'),
        ('CARE 보수 프로젝트', '건', 'row', N_('care'), F_CNT, '', ''),
        ('커머스 재구매', '건', 'row', N_('rb'), F_CNT, '', ''),
        ('반복(관리)', '', 'sec'),
        ('관리 연결 활성 고객(연평균)', '명', 'row', N_('mg_avg'), F_CNT, 'b', f'="이사 고객 × "&TEXT({N["mg_conv"]},"0%")&", 월 이탈 "&TEXT({N["mg_churn"]},"0%")'),
        ('관리 이용 횟수(우리를 거친 것)', '회', 'row', N_('mg_vis'), F_CNT, '', ''),
        ('관리 업체 멤버십 수(연평균)', '곳', 'row', N_('mb_n'), F_CNT, 'b', f'="관리 건수 ÷ 업체 1곳 연 "&{N["mb_cases"]}&"건, 2년 차부터"'),
        ('이사 업체 구독 수(연평균)', '곳', 'row', N_('mvs_n'), F_CNT, 'b', f'="이사 업체 연결 ÷ 업체 1곳 연 "&{N["mvs_cases"]}&"건, 2년 차부터"'),
        ('거래액', '', 'sec'),
        ('총거래액(GMV)', '억원', 'row', E('gmv_t'), F_EOK2, 'b', ''),
        ('  실효 수수료율(매출 ÷ GMV)', '%', 'row', ratio('rev', 'gmv_t'), F_PCT, 'it', ''),
        ('이사 1건 업체 거래액(커머스 포함)', '원', 'row', N_('gmv'), F_CNT, '', '참고: 30평대 6곳 따로 예약 약 213만 원(팀 피드백 대응 근거)'),
        ('시장 점유', '', 'sec'),
        ('연간 이사 가구 대비', '%', 'row', N_('sh_all'), '0.00%', '', ''),
        ('타깃 가구 대비', '%', 'row', N_('sh_tgt'), '0.0%', '', f'="1% = 덱 SOM(타깃 "&TEXT({N["mkt_target"]},"#,##0")&"가구)"'),
        ('운영·인력', '', 'sec'),
        ('매니저 수', '명', 'row', N_('mgn'), '0.0', '', ''),
        ('매니저 1명 월 처리 건수(자동화 반영)', '건', 'row', N_('cap'), '0.0', '', ''),
        ('고정 인력', '명', 'row', N_('hc_n'), '0', '', ''),
    ]
    write(ws, 5, spec)
    ws.freeze_panes = 'C5'

    # ---------------- 단위경제
    ws = sheet('단위당 공헌이익', 'ROOMOVE 이사 1건 계산서와 채널별 단위경제',
               '(단위: 원/건) 시나리오는 오른쪽 위 드롭다운. 공헌이익 ① 유입비 빼기 전은 처음부터 양수여야 함. ② 유입비 뺀 뒤는 채널별로 따로')
    drop(ws)
    head(ws, 4, '(원/건)')
    spec = [
        ('이사 1건 매출(누가 얼마)', '', 'sec'),
        ('입주청소 업체', '원', 'row', N_('u_cl'), F_CNT, 'i1', f'="이용 "&TEXT({N["cl_use"]},"0%")&" × "&TEXT({N["cl_gmv"]},"#,##0")&"원 × "&TEXT({N["cl_take"]},"0%")&" × (1 − 직거래 이탈)"'),
        ('인테리어 부분 시공 업체', '원', 'row', N_('u_pt'), F_CNT, 'i1', f'="이용 "&TEXT({N["pt_use"]},"0%")&" × "&TEXT({N["pt_gmv"]},"#,##0")&"원 × "&TEXT({N["pt_take"]},"0%")'),
        ('에어컨 설치 업체', '원', 'row', N_('u_ac'), F_CNT, 'i1', f'="이용 "&TEXT({N["ac_use"]},"0%")&" × "&TEXT({N["ac_gmv"]},"#,##0")&"원 × "&TEXT({N["ac_take"]},"0%")'),
        ("소비자 '일정 전체 관리 이용료'", '원', 'row', N_('cs'), F_CNT, 'i1', '결제 비율 × 시험가'),
        ('인터넷 가입 연결', '원', 'row', N_('net'), F_CNT, 'i1', f'="이용 "&TEXT({N["net_use"]},"0%")&" × "&TEXT({N["net_fee"]},"#,##0")&"원"'),
        ('커머스 제휴(2년 차부터)', '원', 'row', N_('com'), F_CNT, 'i1', f'="주문 "&TEXT({N["buy"]},"0%")&" × 목록 × 수수료율"'),
        ('이사 업체 월 구독(1건당 환산)', '원', 'row', N_('mvs_u'), F_CNT, 'i1', '참고: 요금은 건수와 무관, 2년 차부터'),
        ('매출 합계', '원', 'row', N_('rpp'), F_CNT, 'b top', ''),
        ('이사 1건 비용', '', 'sec'),
        ('정산·분쟁 충당·건당 운영비', '원', 'row', N_('u_var'), F_CNT, 'i1', ''),
        ('PG 결제 수수료', '원', 'row', N_('pgu'), F_CNT, 'i1', ''),
        ('매니저비', '원', 'row', N_('mgu'), F_CNT, 'i1', '매니저 인건비 ÷ 처리 부하'),
        ('공헌이익 ① 유입비 빼기 전', '원', 'row', N_('u_mv0'), F_CNT, 'b top', '처음부터 양수여야 함'),
        ('채널별 확보비와 공헌이익 ②', '', 'sec'),
        ('자체 유입(광고·자연) 1건 확보비', '원', 'row', N_('cac_ad'), F_CNT, 'i1', '광고비 ÷ 자체 유입 이사'),
        ('공헌이익 ②: 자체 유입', '원', 'row', N_('u_ad'), F_CNT, 'b', ''),
        ('제휴 유입 1건 확보비', '원', 'row', N_('cac_pt'), F_CNT, 'i1', '(제휴처 확보비 + 소개 대가) ÷ 제휴 이사'),
        ('공헌이익 ②: 제휴 유입', '원', 'row', N_('u_pt2'), F_CNT, 'b', ''),
        ('섞은 확보비(전체)', '원', 'row', N_('cac_bl'), F_CNT, 'i1', ''),
        ('공헌이익 ②: 전체 평균', '원', 'row', N_('u_mv'), F_CNT, 'b top', ''),
        ('반복(관리)', '', 'sec'),
        ('관리 1회 매출(연결 수수료 + 관리 업체 멤버십)', '원', 'row', lambda y: f'=IFERROR(({pk("r_mgf", y)}+{pk("r_mbm", y)})/{pk("mg_vis", y)},0)', F_CNT, '', ''),
        ('관리 1회 공헌이익', '원', 'row', N_('u_mg'), F_CNT, 'b', 'PG·충당·알림·매니저 부하 뺀 값'),
        ('관리 고객 1명 연 공헌이익', '원', 'row', N_('u_mgy'), F_CNT, '', '1회 × 연 이용 횟수 × (1 − 직거래 이탈)'),
        ('전체', '', 'sec'),
        ('고정비를 메우는 데 필요한 연 이사 수', '건', 'row', N_('be'), F_CNT, '', '(고정비 − 반복·재구매 공헌) ÷ 이사 1건 공헌이익 ②. 음수면 "1건이 손해"'),
        ('실제 이사 프로젝트', '건', 'row', N_('mv'), F_CNT, '', ''),
    ]
    write(ws, 5, spec)
    ws.freeze_panes = 'C5'

    # ---------------- 민감도(정적 값)
    ms = wb.create_sheet('민감도')
    ms.sheet_view.showGridLines = False
    ms['A1'] = '민감도: 흑자를 좌우하는 가정'; ms['A1'].font = TITLE
    ms['A2'] = ('tools/bm_v4_sensitivity.py가 엑셀로 다시 계산한 값(빌드 시점 고정). 가정을 바꾸면 이 표는 따라 바뀌지 않으니 스크립트를 다시 돌림. '
                '기준: 기본안 3년 차 영업이익'); ms['A2'].font = GREY
    ms.column_dimensions['A'].width = 52
    for col in 'BCDEF': ms.column_dimensions[col].width = 15
    r = 4
    if SENS:
        ms.cell(row=r, column=1, value=f"기본안 3년 차 영업이익 {SENS['base_op3']:.2f}억, 매출 {SENS['base_rev3']:.2f}억").font = BOLD
        r += 2
        ms.cell(row=r, column=1, value='1) 가정 하나를 ±20% 바꿀 때 3년 차 영업이익(억)').font = BOLD
        r += 1
        hdr(ms, r, ['가정', '−20%', '기본', '+20%', '폭(±억)'])
        r += 1
        for row in SENS['tornado']:
            vals = [row['label'], row['lo'], SENS['base_op3'], row['hi'], row['swing']]
            for i, v in enumerate(vals):
                c = ms.cell(row=r, column=1 + i, value=v); c.border = BOX
                if i: c.number_format = '0.00'
            r += 1
        r += 1
        ms.cell(row=r, column=1, value='2) 흑자 조건을 하나씩, 그리고 함께 맞출 때(억)').font = BOLD
        r += 1
        hdr(ms, r, ['조건', '3년 차 매출', '3년 차 영업이익', '3년 누적 영업손익', '뜻'])
        r += 1
        for row in SENS['conditions']:
            vals = [row['label'], row['rev3'], row['op3'], row['cum3'], row.get('note', '')]
            for i, v in enumerate(vals):
                c = ms.cell(row=r, column=1 + i, value=v); c.border = BOX
                if i in (1, 2, 3): c.number_format = '0.00'
            r += 1
        if SENS.get('grid'):
            r += 1
            g = SENS['grid']
            ms.cell(row=r, column=1, value=f"3) {g['title']}").font = BOLD
            r += 1
            hdr(ms, r, [g['corner']] + g['cols'])
            r += 1
            for lab, vals in zip(g['rows'], g['vals']):
                ms.cell(row=r, column=1, value=lab).border = BOX
                for i, v in enumerate(vals):
                    c = ms.cell(row=r, column=2 + i, value=v); c.number_format = '0.00'; c.border = BOX
                r += 1
    else:
        ms.cell(row=r, column=1, value='민감도 json 없이 빌드됨')

    # ---------------- 요약
    ws = sheet('요약', 'ROOMOVE 3개년 BM 요약', '(단위: 억원, %, 건, 원) 노란 칸 드롭다운에서 시나리오 선택. 결정 스위치는 가정 시트 맨 위')
    ws['A4'] = '시나리오 선택'; ws['A4'].font = BOLD
    ws['C4'].fill = SW_FILL
    ws['D4'] = '기본 = 지금 근거로 둔 값 / 흑자 조건 = 가정 시트 연도별 오른쪽 세 칸'; ws['D4'].font = GREY
    ws['A5'] = '=IF(가정!$K$3=0,"가정: 모두 처음 값","가정: 처음 값과 다른 입력 "&가정!$K$3&"개 (가정 시트 주황색 칸)")'
    ws['A5'].font = Font(bold=True, color='C65911')
    head(ws, 6, '주요 추정치')
    spec = [
        ('매출액', '억원', 'row', E('rev'), F_EOK2, 'b', ''),
        ('  YoY', '%', 'row', yoy('rev'), F_PCT, 'it', ''),
        ('매출총이익', '억원', 'row', gp, F_EOK2, '', ''),
        ('영업이익', '억원', 'row', E('op'), F_EOK2, 'b', ''),
        ('  OPM', '%', 'row', ratio('op', 'rev'), F_PCT, 'it', ''),
        ('누적 영업손익', '억원', 'row', E('cum'), F_EOK2, '', ''),
        ('이사 프로젝트', '건', 'row', N_('mv'), F_CNT, '', ''),
        ('이사 1건 공헌이익 ①(유입비 빼기 전)', '원', 'row', N_('u_mv0'), F_CNT, 'b', ''),
        ('이사 1건 공헌이익 ②(자체 유입)', '원', 'row', N_('u_ad'), F_CNT, '', ''),
        ('이사 1건 공헌이익 ②(제휴 유입)', '원', 'row', N_('u_pt2'), F_CNT, '', ''),
    ]
    r = write(ws, 7, spec) + 1
    ws.cell(row=r, column=1, value='수익원별 매출(선택 시나리오)').font = BOLD
    r += 1
    for i, v in enumerate(['(억원)', '', '1년 차E', '2년 차E', '3년 차E', '3년 합계']):
        cc = ws.cell(row=r, column=1 + i, value=v); cc.font = BOLD; cc.border = HDRLINE
        cc.alignment = Alignment(horizontal='left' if i == 0 else 'right')
    r += 1
    src_rows = [('① 업체 연결 수수료(이사 고객)', 'r_svc'), ('① 업체 연결 수수료(관리 연결, 반복)', 'r_mgf'), ('① 업체 연결 수수료(CARE)', 'r_care'),
                ("② 소비자 '일정 전체 관리 이용료'", 'r_cs'), ('③ 인터넷 설치·가입 연결', 'r_net'),
                ('④ 업체 월 멤버십(관리·이사 업체, 반복)', 'r_mem'), ('⑤ 커머스 제휴(2년 차부터)', 'r_comt'), ('보험·매물·고객 멤버십', None), ('합계', 'rev'),
                ('(참고) 반복매출 소계', 'r_rec')]
    for lab, key in src_rows:
        ws.cell(row=r, column=1, value=lab).font = BOLD if key == 'rev' else Font()
        for y in (1, 2, 3):
            cc = ws.cell(row=r, column=2 + y, value=(f'={pk(key, y)}/억' if key else 0)); cc.number_format = F_EOK2
        cc = ws.cell(row=r, column=6, value=f'=SUM(C{r}:E{r})'); cc.number_format = F_EOK2
        r += 1
    r += 1
    ws.cell(row=r, column=1, value='시나리오 비교').font = BOLD
    r += 1
    for i, v in enumerate(['(억원)', '', '1년 차E', '2년 차E', '3년 차E', '3년 합계']):
        cc = ws.cell(row=r, column=1 + i, value=v); cc.font = BOLD; cc.border = HDRLINE
        cc.alignment = Alignment(horizontal='left' if i == 0 else 'right')
    r += 1
    for sc in ('기본', SC_B):
        for lab, key in (('매출액', 'rev'), ('영업이익', 'op')):
            ws.cell(row=r, column=1, value=f'{sc}: {lab}')
            for y in (1, 2, 3):
                cc = ws.cell(row=r, column=2 + y, value=f'={eng(key, sc, y)}/억'); cc.number_format = F_EOK2
            cc = ws.cell(row=r, column=6, value=f'=SUM(C{r}:E{r})'); cc.number_format = F_EOK2
            r += 1
    ch = BarChart(); ch.type = 'col'; ch.title = '매출액과 영업이익(억원, 선택 시나리오)'
    ch.add_data(Reference(ws, min_col=3, max_col=5, min_row=7, max_row=7), from_rows=True, titles_from_data=False)
    ch.add_data(Reference(ws, min_col=3, max_col=5, min_row=10, max_row=10), from_rows=True, titles_from_data=False)
    ch.series[0].tx = SeriesLabel(v='매출액'); ch.series[1].tx = SeriesLabel(v='영업이익')
    ch.set_categories(Reference(ws, min_col=3, max_col=5, min_row=6, max_row=6))
    ch.height, ch.width = 7.5, 16
    ws.add_chart(ch, f'A{r + 2}')

    order = ['요약', '손익계산서', '지표값', '단위당 공헌이익', '민감도', '가정', '계산', '월별방문', '확장 범위', '측정할 숫자', '변경 이력']
    wb._sheets = [wb[n] for n in order]
    for n in order:
        wb[n].sheet_properties.tabColor = {'요약': '1F3864', '손익계산서': '1F3864', '지표값': '1F3864', '단위당 공헌이익': '1F3864',
                                           '민감도': '1F3864', '가정': 'FFC000', '계산': '808080'}.get(n, 'BFBFBF')
    from openpyxl.styles import Protection
    wb['계산']['K4'].protection = Protection(locked=False)
    wb.active = 0


def build(out, sens_path=None, names_out=None):
    SENS = json.load(open(sens_path, encoding='utf-8')) if sens_path else None
    if SENS:
        for row in SENS['tornado']:
            s = row['swing']
            if s >= 0.5:
                BIG[row['key']] = ('★' if s >= 1.0 else '☆', f"±{s:.2f}")
    wb = Workbook()
    ga = wb.active
    ga.title = '가정'
    ga['A1'] = 'ROOMOVE 3개년 BM 가정 v4 (2026-12-03 확정 논리)'; ga['A1'].font = TITLE
    ga['A2'] = ('사용법: ① 노란 칸(선택)과 파란 글씨 값만 바꾸면 요약·손익계산서·지표값·단위당 공헌이익이 모두 따라 바뀝니다. '
                '② 처음 값과 달라진 칸은 주황색으로 표시됩니다. ③ 회색 글씨·흰 칸은 수식이니 고치지 마세요.\n'
                '④ 근거 성격: 공식·공시 / 업체 자료 / 언론 / 가정·팀 추정(근거 없음). 측정 방법은 근거 칸과 "측정할 숫자" 시트에. '
                '⑤ J열 ★·☆ = 민감도 시트 기준 결과를 크게 움직이는 가정(±20%일 때 3년 차 영업이익 ★ 1억 이상, ☆ 0.5억 이상).')
    ga['A2'].font = Font(color='1F3864', size=10)
    ga['A2'].alignment = Alignment(wrap_text=True, vertical='top')
    ga.merge_cells('A2:J2')
    ga.row_dimensions[2].height = 62
    ga['A3'] = '=IF(K3=0,"지금은 모두 처음 값입니다.","처음 값과 다른 입력: "&K3&"개 (주황색 칸)")'
    ga['A3'].font = Font(bold=True, color='C65911')
    ga['K3'] = '=SUM(K5:K400)'
    ga.column_dimensions['K'].hidden = True
    name = {}
    CHANGED = PatternFill(start_color='F8CBAD', end_color='F8CBAD', fill_type='solid')
    CHANGED_FONT = Font(bold=True, color='C65911')
    from openpyxl.formatting.rule import FormulaRule

    def mark_changed(cell, default):
        lit = f'"{default}"' if isinstance(default, str) else repr(default)
        ga.conditional_formatting.add(cell.coordinate, FormulaRule(formula=[f'{cell.coordinate}<>{lit}'], fill=CHANGED, font=CHANGED_FONT))
        return f'({cell.coordinate}<>{lit})'

    def mark_big(r, key):
        if key not in BIG:
            return
        star, sens = BIG[key]
        a = ga.cell(row=r, column=1); a.fill = BIG_FILL; a.font = BIG_FONT
        j = ga.cell(row=r, column=10, value=f'{star} {sens}억')
        j.fill = BIG_FILL; j.font = BIG_FONT; j.border = BOX

    def validate(cell, f, key):
        if f == 'pct':
            top = 0.95 if key == 'pshare' else (0.95 if key == 'auto' else 1)
            dvx = DataValidation(type='decimal', operator='between', formula1='0', formula2=str(top),
                                 showErrorMessage=True, errorTitle='입력 범위',
                                 error=f'0%~{int(top * 100)}% 사이로 입력하세요.')
        else:
            lo = '1' if key in ('hc', 'mgcap') else '0'
            dvx = DataValidation(type='decimal', operator='greaterThanOrEqual', formula1=lo,
                                 showErrorMessage=True, errorTitle='입력 범위', error=f'{lo} 이상의 숫자로 입력하세요.')
        ga.add_data_validation(dvx); dvx.add(cell)

    r = 5
    ga.cell(row=r, column=1, value='0. 결정 스위치 (두 시나리오 모두에 적용)').font = BOLD
    ga.cell(row=r, column=1).fill = SEC_FILL
    r += 1
    hdr(ga, r, ['결정', '', '선택', '처음 값', '뜻'])
    ga.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
    r += 1
    dv = DataValidation(type='list', formula1='"예,아니오"', allow_blank=False)
    ga.add_data_validation(dv)
    for k, lab, v, desc in SWITCH:
        ga.cell(row=r, column=1, value=lab)
        c = ga.cell(row=r, column=3, value=v); c.font = BLUE_B; c.fill = SW_FILL
        c.alignment = Alignment(horizontal='center', wrap_text=True)
        dv.add(c)
        ga.cell(row=r, column=4, value=v).font = GREY
        ga.cell(row=r, column=11, value=f'=--{mark_changed(c, v)}')
        ga.cell(row=r, column=5, value=desc).alignment = WRAP
        ga.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
        for cc in range(1, 10): ga.cell(row=r, column=cc).border = BOX
        ga.row_dimensions[r].height = 42
        name[k] = f'가정!$C${r}'
        r += 1

    r += 1
    ga.cell(row=r, column=1, value='1. 공통 가정 (두 시나리오 같은 값)').font = BOLD
    ga.cell(row=r, column=1).fill = SEC_FILL
    r += 1
    hdr(ga, r, ['항목', '단위', '값', '처음 값', '근거 성격', '근거·출처·측정 방법', '', '', '', BIG_HDR])
    ga.merge_cells(start_row=r, start_column=6, end_row=r, end_column=9)
    r += 1
    for item in COMMON:
        if item[0] == '#':
            ga.cell(row=r, column=1, value=item[1]).font = Font(bold=True, color='1F3864')
            for cc in range(1, 10): ga.cell(row=r, column=cc).fill = PatternFill('solid', fgColor='DDEBF7')
            r += 1
            continue
        if item[0] == '!':
            n = ga.cell(row=r, column=1, value=item[1])
            n.font = Font(bold=True, color='833C0B'); n.alignment = Alignment(wrap_text=True, vertical='center')
            ga.merge_cells(start_row=r, start_column=1, end_row=r, end_column=9)
            for cc in range(1, 10):
                ga.cell(row=r, column=cc).fill = PatternFill('solid', fgColor='FCE4D6'); ga.cell(row=r, column=cc).border = BOX
            ga.row_dimensions[r].height = 32
            r += 1
            continue
        k, lab, unit, f, v, kind, src = item
        ga.cell(row=r, column=1, value=lab)
        ga.cell(row=r, column=2, value=unit)
        c = ga.cell(row=r, column=3, value=v); c.font = BLUE; c.fill = INPUT_FILL; c.number_format = FMT[f]
        validate(c, f, k)
        d = ga.cell(row=r, column=4, value=v); d.font = GREY; d.number_format = FMT[f]
        ga.cell(row=r, column=11, value=f'=--{mark_changed(c, v)}')
        ga.cell(row=r, column=5, value=kind)
        ga.cell(row=r, column=6, value=src).alignment = WRAP
        ga.merge_cells(start_row=r, start_column=6, end_row=r, end_column=9)
        for cc in range(1, 10): ga.cell(row=r, column=cc).border = BOX
        mark_big(r, k)
        name[k] = f'가정!$C${r}'
        r += 1

    r += 1
    ga.cell(row=r, column=1, value='2. 연도별 가정 (기본안 / 흑자 조건, 처음 값과 다르면 주황색)').font = BOLD
    ga.cell(row=r, column=1).fill = SEC_FILL
    r += 1
    hdr(ga, r, ['항목', '단위'] + SC_LABEL + ['근거·출처', BIG_HDR])
    r += 1
    yname = {}
    for k, lab, unit, f, a, b, src in YEARLY:
        ga.cell(row=r, column=1, value=lab)
        ga.cell(row=r, column=2, value=unit)
        terms = []
        for i, v in enumerate(a + b):
            c = ga.cell(row=r, column=3 + i, value=v); c.font = BLUE; c.fill = INPUT_FILL; c.number_format = FMT[f]
            validate(c, f, k)
            terms.append(mark_changed(c, v))
        ga.cell(row=r, column=11, value='=' + '+'.join(terms))
        ga.cell(row=r, column=9, value=src).alignment = WRAP
        for cc in range(1, 10): ga.cell(row=r, column=cc).border = BOX
        mark_big(r, k)
        yname[k] = r
        r += 1
    ga.column_dimensions['A'].width = 50
    ga.column_dimensions['B'].width = 8
    for col in 'CDEFGH': ga.column_dimensions[col].width = 13
    ga.column_dimensions['I'].width = 60
    ga.column_dimensions['J'].width = 22
    ga.freeze_panes = 'A5'

    # ---------------- 월별 방문
    mv = wb.create_sheet('월별방문')
    mv['A1'] = '월별 방문 수 = MIN(상한, 첫 달 × (1+성장률)^(월−1))'; mv['A1'].font = BOLD
    hdr(mv, 2, ['개월차', '연차', '방문 수'])
    for m in range(1, 37):
        rr = 2 + m
        mv.cell(row=rr, column=1, value=m)
        mv.cell(row=rr, column=2, value=f'=ROUNDUP(A{rr}/12,0)')
        c = mv.cell(row=rr, column=3, value=f"=MIN({name['vcap']},{name['v1']}*(1+{name['vg']})^(A{rr}-1))")
        c.number_format = FMT['cnt']
    mv.column_dimensions['C'].width = 12

    # ---------------- 계산 엔진
    pl = wb.create_sheet('계산')
    pl['A1'] = '계산 엔진: 기본안·흑자 조건 전체 (보고용 표는 요약·손익계산서·지표값·단위당 공헌이익 시트)'; pl['A1'].font = TITLE
    pl['A2'] = '단위: 건·원. 모든 값은 가정에서 계산한 당사 추정이며 MVP 결과로 다시 산정'
    pl['A2'].font = GREY
    hdr(pl, 4, ['구분', '항목'] + SC_LABEL + ['계산식'])
    N = name

    def Y(k, col):
        return f'가정!{col}${yname[k]}'

    rows = []

    def add(sec_, key, lab, f, fn, desc, keyrow=False):
        rows.append((sec_, key, lab, f, fn, desc, keyrow))

    arr = '{0,1,2,3,4,5,6,7,8,9,10,11}'
    m_ = N['mg_churn']
    f_s = f'SUMPRODUCT((1-{m_})^{arr})/12'
    f_n = f'SUMPRODUCT((12-{arr})*(1-{m_})^{arr})/144'

    # 유입
    add('유입', 'visits', '방문 수(연)', 'cnt', lambda c, y: f'=SUMIF(월별방문!$B$3:$B$38,{y},월별방문!$C$3:$C$38)', '월별방문 시트 합')
    add('유입', 'own', '자체 유입 이사 프로젝트', 'cnt', lambda c, y: f"={{visits}}*{N['c1']}*{N['c2']}*{N['c3']}*{Y('ramp', c)}", '방문 × 가입 × 일정표 × 예약 × 가동 비율')
    add('유입', 'mv', '이사 프로젝트(제휴 채널 포함)', 'cnt', lambda c, y: f"={{own}}/(1-{Y('pshare', c)})", '자체 ÷ (1 − 제휴 비중)', True)
    add('유입', 'pmv', '제휴 채널 이사 프로젝트', 'cnt', lambda c, y: '={mv}-{own}', '')
    add('유입', 'ppp', '제휴처 1곳당 연 이사 건수', 'cnt', lambda c, y: f"=IFERROR({{pmv}}/{Y('partners', c)},0)", '')
    add('유입', 'care', 'CARE 욕실·설비 보수 프로젝트', 'cnt', lambda c, y: f"={{mv}}*{Y('care_ratio', c)}", '이사 × 비율')
    add('회원·MAU', 'join', '그해 자체 가입', 'cnt', lambda c, y: f"={{visits}}*{N['c1']}*{Y('ramp', c)}", '')
    add('회원·MAU', 'mnew', '그해 신규 회원', 'cnt', lambda c, y: '={join}+{pmv}', '')
    add('회원·MAU', 'mem', '누적 회원(연말)', 'cnt', lambda c, y: '={mnew}' if y == 1 else '={mnew}+{mem@prev}', '')
    add('회원·MAU', 'mau', 'MAU(연평균, 추정)', 'cnt', lambda c, y: f"={{mnew}}/12*{N['act_m']}" if y == 1 else f"={{mnew}}/12*{N['act_m']}+{{mem@prev}}*{N['mau_rate']}", '')
    add('유입', 'cumv', '누적 이사 고객(올해까지)', 'cnt', lambda c, y: '={mv}' if y == 1 else '={mv}+{cumv@prev}', '')
    add('유입', 'com_on', '커머스 운영(1=운영)', 'cnt', lambda c, y: f"=IF({y}>={N['com_start']},1,0)", '2년 차부터(사용자 확정 2026-12-03)')
    add('유입', 'rb', '커머스 재구매(지난해까지 고객 × 비율)', 'cnt', lambda c, y: '=0' if y == 1 else f"={{com_on}}*{{cumv@prev}}*{N['rb_rate']}", '유입비 0')
    add('유입', 'sh_all', '연간 이사 가구 대비', 'pct', lambda c, y: f"=IFERROR({{mv}}/{N['mkt_moves']},0)", '')
    add('유입', 'sh_tgt', '타깃 가구 대비', 'pct', lambda c, y: f"=IFERROR({{mv}}/{N['mkt_target']},0)", '덱 SOM 1%와 비교')
    add('유입', 'n', '프로젝트 합계(이사 + CARE)', 'cnt', lambda c, y: '={mv}+{care}', '')
    # 관리(반복)
    add('관리', 'mg_new', '그해 관리 연결을 시작한 고객', 'cnt',
        lambda c, y: (f"={{mv}}*{N['mg_first']}*{N['mg_conv']}" if y == 1 else
                      f"=({{mv}}*{N['mg_first']}+{{mv@prev}}*(1-{N['mg_first']}))*{N['mg_conv']}"),
        '입주 뒤 첫 계절 관리부터: 올해 이사 고객 × 같은 해 비율 + 지난해 이사 고객 × 나머지, × 전환율')
    add('관리', 'mg_avg', '관리 활성 고객(연평균)', 'cnt',
        lambda c, y: f'={{mg_new}}*{f_n}' if y == 1 else f'={{mg_end@prev}}*{f_s}+{{mg_new}}*{f_n}', '월 이탈 반영 평균 잔존', True)
    add('관리', 'mg_end', '관리 활성 고객(연말)', 'cnt',
        lambda c, y: f'={{mg_new}}*{f_s}' if y == 1 else f'={{mg_end@prev}}*(1-{m_})^12+{{mg_new}}*{f_s}', '')
    add('관리', 'mg_vis', '관리 이용 횟수(우리를 거친 것)', 'cnt', lambda c, y: f"={{mg_avg}}*{N['mg_freq']}*(1-{N['mg_leak']})", '활성 × 연 횟수 × (1 − 직거래 이탈)')
    add('관리', 'mg_gmv', '관리 거래액', 'won', lambda c, y: f"={{mg_vis}}*{N['mg_price']}", '업체에 직접 결제')
    add('관리', 'mg_fee', '관리 연결 수수료(건당)', 'won', lambda c, y: f"={{mg_gmv}}*{N['mg_take']}", '관리 거래액 × 수수료율. 1년 차 하반기부터')
    add('관리', 'mb_on', '업체 월 멤버십 운영(1=운영)', 'cnt', lambda c, y: f"=IF({y}>={N['mb_start']},1,0)", '2년 차부터(기본값)')
    add('관리', 'mb_n', '관리 업체 멤버십 수(연평균)', 'cnt', lambda c, y: f"={{mb_on}}*IF({{mg_vis}}>0,ROUNDUP({{mg_vis}}/{N['mb_cases']},0),0)", '관리 건수 ÷ 업체 1곳 연 배정 건수(올림)', True)
    add('관리', 'mvs_n', '이사 업체 구독 수(연평균)', 'cnt', lambda c, y: f"={{mb_on}}*IF({{mv}}>0,ROUNDUP({{mv}}*{N['mv_use']}/{N['mvs_cases']},0),0)", '이사 업체 연결 건수 ÷ 업체 1곳 연 이사(올림). 요금은 건수와 무관', True)
    # 1건 매출
    add('1건 매출', 'ctk', '적용 커머스 수수료율', 'pct', lambda c, y: f"=IF({N['sw_com']}=\"예\",{Y('ctake', c)},{N['aff_take']})", '스위치 아니오(처음 값)면 제휴 3%')
    add('1건 매출', 'u_cl', '이사 1건: 입주청소', 'won', lambda c, y: f"={N['cl_use']}*{N['cl_gmv']}*{N['cl_take']}*(1-{N['leak']})", '')
    add('1건 매출', 'u_pt', '이사 1건: 부분 시공', 'won', lambda c, y: f"={N['pt_use']}*{N['pt_gmv']}*{N['pt_take']}*(1-{N['leak']})", '')
    add('1건 매출', 'u_ac', '이사 1건: 에어컨 설치', 'won', lambda c, y: f"={N['ac_use']}*{N['ac_gmv']}*{N['ac_take']}*(1-{N['leak']})", '')
    add('1건 매출', 'svc', '이사 1건: ① 업체 연결 수수료', 'won', lambda c, y: '={u_cl}+{u_pt}+{u_ac}', '(청소 + 부분 시공 + 에어컨) × (1 − 이탈). 이사 업체는 건당 과금 없음')
    add('1건 매출', 'cs', "이사 1건: ② 변경까지 맡기기", 'won', lambda c, y: f"={N['cs_use']}*{N['cs_price']}", '결제 비율 × 이용료')
    add('1건 매출', 'net', '이사 1건: ③ 인터넷 가입 연결', 'won', lambda c, y: f"={N['net_use']}*{N['net_fee']}", '')
    add('1건 매출', 'com', '이사 1건: ⑤ 커머스 제휴', 'won', lambda c, y: f"={{com_on}}*{N['buy']}*{Y('basket', c)}*{{ctk}}", '운영 × 주문 비율 × 목록 × 수수료율')
    add('1건 매출', 'mvs_u', '이사 1건: ④ 이사 업체 구독(1건당 환산, 참고)', 'won', lambda c, y: '=IFERROR({r_mbv}/{mv},0)', '월 구독 매출 ÷ 이사 건수. 실제 과금은 건수와 무관')
    add('1건 매출', 'rpp', '이사 1건 매출 합계', 'won', lambda c, y: '={svc}+{cs}+{net}+{com}+{mvs_u}', '', True)
    add('1건 매출', 'gmv', '이사 1건 업체 거래액(커머스 포함)', 'won',
        lambda c, y: f"={N['cl_use']}*{N['cl_gmv']}+{N['pt_use']}*{N['pt_gmv']}+{N['mv_use']}*{N['mv_gmv']}+{N['ac_use']}*{N['ac_gmv']}+{{com_on}}*{N['buy']}*{Y('basket', c)}", '')
    add('1건 매출', 'rb_rpp', '재구매 1건: 커머스 수수료', 'won', lambda c, y: f"={N['rb_basket']}*{{ctk}}", '')
    add('1건 매출', 'care_rpp', 'CARE 1건 매출', 'won', lambda c, y: f"={N['care_gmv']}*{N['pt_take']}*(1-{N['leak']})", '')
    add('1건 매출', 'gmv_t', '총거래액(GMV)', 'won', lambda c, y: f"={{mv}}*{{gmv}}+{{care}}*{N['care_gmv']}+{{rb}}*{N['rb_basket']}+{{mg_gmv}}", '')
    # 매출
    add('매출', 'r_svc', '① 업체 연결 수수료: 이사', 'won', lambda c, y: '={mv}*{svc}', '')
    add('매출', 'r_care', '① 업체 연결 수수료: CARE', 'won', lambda c, y: '={care}*{care_rpp}', '')
    add('매출', 'r_mgf', '① 업체 연결 수수료: 관리 연결(반복)', 'won', lambda c, y: '={mg_fee}', '')
    add('매출', 'r_fee', '① 업체 연결 수수료 소계', 'won', lambda c, y: '={r_svc}+{r_care}+{r_mgf}', '', True)
    add('매출', 'r_cs', "② 소비자 '변경까지 맡기기'", 'won', lambda c, y: '={mv}*{cs}', '', True)
    add('매출', 'r_net', '③ 인터넷 설치·가입 연결', 'won', lambda c, y: '={mv}*{net}', '', True)
    add('매출', 'r_mbm', '④ 업체 월 멤버십: 관리 업체', 'won', lambda c, y: f"={{mb_n}}*{N['mb_price']}*12", '')
    add('매출', 'r_mbv', '④ 업체 월 멤버십: 이사 업체 구독', 'won', lambda c, y: f"={{mvs_n}}*{N['mvs_price']}*12", '')
    add('매출', 'r_mem', '④ 업체 월 멤버십 소계', 'won', lambda c, y: '={r_mbm}+{r_mbv}', '', True)
    add('매출', 'r_rec', '(참고) 반복매출 = 관리 연결 수수료 + 업체 월 멤버십', 'won', lambda c, y: '={r_mgf}+{r_mem}', '')
    add('매출', 'r_com', '⑤ 커머스: 이사 주문', 'won', lambda c, y: '={mv}*{com}', '')
    add('매출', 'r_rb', '⑤ 커머스: 재구매', 'won', lambda c, y: '={rb}*{rb_rpp}', '')
    add('매출', 'r_comt', '⑤ 커머스 제휴 소계', 'won', lambda c, y: '={r_com}+{r_rb}', '', True)
    add('매출', 'r_p', '제휴처 이용료(B2B)', 'won', lambda c, y: f"=IF({N['sw_pfee']}=\"예\",{Y('partners', c)}*{N['p_fee']}*12*{N['p_act']},0)", '스위치')
    add('매출', 'rev', '매출 합계', 'won', lambda c, y: '={r_fee}+{r_cs}+{r_net}+{r_mem}+{r_comt}+{r_p}', '', True)
    # 비용
    add('비용', 'ads', '광고비(자체 유입)', 'won', lambda c, y: f"={{visits}}*{Y('ramp', c)}*{Y('paid', c)}*{N['cpc']}", '방문 × 가동 × 유료 비중 × 클릭당')
    add('비용', 'cac_ad', '자체 유입 이사 1건 확보비', 'won', lambda c, y: '=IFERROR({ads}/{own},0)', '')
    add('비용', 'lvcac', 'CARE 신규 고객 유입비', 'won', lambda c, y: f"={{care}}*(1-{N['reuse']})*{{cac_ad}}", '')
    add('비용', 'pcac', '제휴처 확보비', 'won', lambda c, y: f"={Y('partners', c)}*{N['p_cac']}", '')
    add('비용', 'pref', '제휴처 소개 대가', 'won', lambda c, y: f"={{pmv}}*{N['p_ref']}", '')
    add('비용', 'cac_pt', '제휴 유입 이사 1건 확보비', 'won', lambda c, y: '=IFERROR(({pcac}+{pref})/{pmv},0)', '')
    add('비용', 'cac_bl', '섞은 이사 1건 확보비', 'won', lambda c, y: '=IFERROR(({ads}+{pcac}+{pref})/{mv},0)', '')
    add('비용', 'autoe', '적용 자동화율', 'pct', lambda c, y: f"=IF({N['sw_auto']}=\"예\",MIN(0.95,{Y('auto', c)}),0)", '100%는 쓰지 않음(최대 95%)')
    add('비용', 'cap', '매니저 1명 월 처리 건수(자동화 반영)', 'dec', lambda c, y: f"={Y('mgcap', c)}/(1-{{autoe}})", '')
    add('비용', 'load', '매니저 부하(이사 1건 = 1)', 'dec', lambda c, y: f"={{mv}}+{{care}}*{N['care_load']}+{{mg_vis}}*{N['mg_load']}", '')
    add('비용', 'mgn', '매니저 수', 'dec', lambda c, y: '=MAX(1,{load}/12/{cap})', '최소 1명', True)
    add('비용', 'mgc', '매니저 비용', 'won', lambda c, y: f"={{mgn}}*{N['mg_cost']}*12", '')
    add('비용', 'pg_on', '커머스 결제를 우리가 받음(1=예)', 'cnt', lambda c, y: f"=IF(AND({N['sw_com']}=\"예\",{{com_on}}=1),1,0)", '스위치 아니오면 0')
    add('비용', 'com_gmv', '커머스 거래액', 'won', lambda c, y: f"={{com_on}}*({{mv}}*{N['buy']}*{Y('basket', c)}+{{rb}}*{N['rb_basket']})", '')
    add('비용', 'pay', '우리가 결제 받는 금액', 'won', lambda c, y: '={r_cs}+{r_mem}+{pg_on}*{com_gmv}', '소비자 유료 + 멤버십 (+ 입점 판매)')
    add('비용', 'pg_rt', '적용 PG 수수료율', 'pct', lambda c, y: (
        f"=IF({{pay}}<={N['pgt1']},{N['pg1']},IF({{pay}}<={N['pgt2']},{N['pg2']},"
        f"IF({{pay}}<={N['pgt3']},{N['pg3']},IF({{pay}}<={N['pgt4']},{N['pg4']},{N['pg5']}))))"), '결제액 구간')
    add('비용', 'pg', 'PG 결제 수수료', 'won', lambda c, y: '={pay}*{pg_rt}', '')
    add('비용', 'var', '변동비(정산·분쟁 충당 + 건당 운영비)', 'won', lambda c, y: f"={{rev}}*{N['var_rate']}+({{n}}+{{rb}})*{N['var_case']}+{{mg_vis}}*{N['var_mg']}", '')
    add('비용', 'hc_n', '고정 인력 수', 'cnt', lambda c, y: f"={Y('hc', c)}", '')
    add('비용', 'f_hc', '고정 인건비(개발·기획·영업)', 'won', lambda c, y: f"={{hc_n}}*{N['hc_cost']}*12", '')
    add('비용', 'f_etc', '서버·법무·사무·AI', 'won', lambda c, y: f"={N['etc']}*12", '')
    add('비용', 'f_dev', '초기 개발비', 'won', lambda c, y: f"=IF({y}=1,{N['dev']},0)", '')
    add('비용', 'f_reg', '운송플랫폼 등록·이용요금 신고 대응', 'won', lambda c, y: f"=IF({y}>=2,{N['plat_reg']},0)", '2년 차부터')
    add('비용', 'fix', '고정비', 'won', lambda c, y: '={f_hc}+{f_etc}+{f_dev}+{f_reg}', '')
    add('비용', 'cost', '비용 합계', 'won', lambda c, y: '={ads}+{lvcac}+{pcac}+{pref}+{mgc}+{pg}+{var}+{fix}', '', True)
    # 손익
    add('손익', 'op', '영업손익', 'won', lambda c, y: '={rev}-{cost}', '', True)
    add('손익', 'cum', '누적 영업손익', 'won', lambda c, y: '={op}' if y == 1 else '={op}+{cum@prev}', '')
    add('손익', 'rev_e', '매출(억)', 'eok2', lambda c, y: '={rev}/억', '', True)
    add('손익', 'op_e', '영업손익(억)', 'eok2', lambda c, y: '={op}/억', '', True)
    add('손익', 'cum_e', '누적 영업손익(억)', 'eok2', lambda c, y: '={cum}/억', '', True)
    # 단위경제
    add('단위경제', 'mgu', '매니저비(이사 1건 기준)', 'won', lambda c, y: '=IFERROR({mgc}/{load},0)', '')
    add('단위경제', 'pgu', '이사 1건 PG 수수료', 'won', lambda c, y: f"=({{cs}}+{{pg_on}}*{{com_on}}*{N['buy']}*{Y('basket', c)})*{{pg_rt}}", '')
    add('단위경제', 'u_var', '이사 1건 변동비', 'won', lambda c, y: f"={{rpp}}*{N['var_rate']}+{N['var_case']}", '')
    add('단위경제', 'u_mv0', '이사 1건 공헌이익 ①(유입비 빼기 전)', 'won', lambda c, y: '={rpp}-{u_var}-{pgu}-{mgu}', '', True)
    add('단위경제', 'u_ad', '이사 1건 공헌이익 ②(자체 유입)', 'won', lambda c, y: '={u_mv0}-{cac_ad}', '', True)
    add('단위경제', 'u_pt2', '이사 1건 공헌이익 ②(제휴 유입)', 'won', lambda c, y: '=IF({pmv}>0,{u_mv0}-{cac_pt},0)', '제휴 유입이 없는 해는 0', True)
    add('단위경제', 'u_mv', '이사 1건 공헌이익 ②(전체 평균)', 'won', lambda c, y: '={u_mv0}-{cac_bl}', '', True)
    add('단위경제', 'u_mg', '관리 1회 공헌이익', 'won',
        lambda c, y: f"=IF({{mg_vis}}>0,({{r_mgf}}*(1-{N['var_rate']})+{{r_mbm}}*(1-{N['var_rate']}-{{pg_rt}}))/{{mg_vis}}-{N['var_mg']}-{{mgu}}*{N['mg_load']},0)", '')
    add('단위경제', 'u_mgy', '관리 고객 1명 연 공헌이익', 'won', lambda c, y: f"={{u_mg}}*{N['mg_freq']}*(1-{N['mg_leak']})", '')
    add('단위경제', 'u_rb', '재구매 1건 공헌이익', 'won', lambda c, y: f"={{rb_rpp}}*(1-{N['var_rate']})-{N['var_case']}-{N['rb_basket']}*{{pg_on}}*{{pg_rt}}", '')
    add('단위경제', 'be', '고정비를 메우는 데 필요한 연 이사 수', 'cnt',
        lambda c, y: '=IF({u_mv}<=0,"1건이 손해",MAX(0,{fix}-{r_p}-{rb}*{u_rb}-{mg_vis}*{u_mg})/{u_mv})', '')

    R = {}
    for i, (sec_, key, *_rest) in enumerate(rows):
        R[key] = 5 + i
    prev_sec = None
    for sec_, key, lab, f, fn, desc, keyrow in rows:
        rr = R[key]
        pl.cell(row=rr, column=1, value=sec_ if sec_ != prev_sec else None)
        prev_sec = sec_
        pl.cell(row=rr, column=2, value=lab)
        for sc in ('A', 'B'):
            for yi, col in enumerate(COLS[sc]):
                y = yi + 1
                formula = fn(col, y)
                prev = COLS[sc][yi - 1] if yi > 0 else None

                def sub(m):
                    k = m.group(1)
                    if k.endswith('@prev'):
                        return f'{prev}{R[k[:-5]]}'
                    return f'{col}{R[k]}'
                formula = re.sub(r'\{([a-z_0-9]+(?:@prev)?)\}', sub, formula)
                c = pl.cell(row=rr, column=3 + (0 if sc == 'A' else 3) + yi, value=formula)
                c.number_format = FMT[f]
        pl.cell(row=rr, column=9, value=desc).font = GREY
        for cc in range(1, 10):
            cell = pl.cell(row=rr, column=cc)
            cell.border = BOX
            if keyrow:
                cell.fill = KEY_FILL
                if cc <= 8: cell.font = BOLD
    r = 5 + len(rows)
    pl.column_dimensions['A'].width = 10
    pl.column_dimensions['B'].width = 42
    for col in 'CDEFGH': pl.column_dimensions[col].width = 15
    pl.column_dimensions['I'].width = 50
    pl.freeze_panes = 'C5'
    ch = BarChart(); ch.type = 'col'
    ch.title = '매출과 영업손익(억 원): 기본 1~3년 차 | 흑자 조건 1~3년 차'
    data = Reference(pl, min_col=2, max_col=8, min_row=R['rev_e'], max_row=R['op_e'])
    ch.add_data(data, from_rows=True, titles_from_data=True)
    ch.set_categories(Reference(pl, min_col=3, max_col=8, min_row=4, max_row=4))
    ch.height, ch.width = 9, 22
    pl.add_chart(ch, f'B{r + 2}')

    # ---------------- 확장 범위
    sc = wb.create_sheet('확장 범위')
    sc['A1'] = '단계별 확장 범위와 수익원 (2026-12-03 확정 논리)'; sc['A1'].font = TITLE
    sc['A2'] = '정체성(제안): 집이 바뀔 때마다 대신 맞춰 주는 홈매니저. 지금은 이사 일정 자동 조율 + 새집 배치 시뮬레이션(인테리어 부분 시공·입주청소·이사·인터넷 설치·에어컨 설치·가구·가전 배송 6곳)'
    sc['A2'].font = GREY
    hdr(sc, 3, ['', '1년 차: 이사 일정 자동 조율', '2년 차: 입주 뒤 관리 + 커머스 제휴', '3년 차: 제휴 채널 확대 + CARE'])
    scope = [
        ('돈 내는 쪽과 수익원', '① 업체 연결 수수료(청소·인테리어 부분 시공·에어컨 + 하반기 관리 연결) ② 소비자 일정 전체 관리 이용료 ③ 인터넷 가입 연결', '+ ④ 업체 월 멤버십(관리·이사 업체) ⑤ 커머스 제휴 3%(판매 링크 + 배송일 맞춤)', '+ CARE 보수 공사 연결'),
        ('고객을 만나는 길', '준비형 키워드·SNS(광고), 입주 커뮤니티', '+ 중개사·관리회사·건설사 제휴(무료 도구 + 소개 대가)', '제휴 채널 비중 기본 50%, 흑자 조건 80%'),
        ('다음 단계로 넘어갈 조건', '이사 1건 공헌이익 ① > 0, 매니저 처리 건수(MVP)', '입주 6개월 재문의율, 멤버십 업체 유지', '제휴처 1곳당 연 이사 건수, 2년 차 관리 유지율'),
        ('하지 않는 것', '이사 업체 건당 과금(정액 포함, 화물법 제34조의7), 이사 계약 대리, 1,500만 원 이상 공사 무등록 업체 연결', '직매입·물류·재고, 정기 가사 청소 축', '보험 직접 인수, 매물 중개, 고객 멤버십(매출 0)'),
    ]
    for i, row in enumerate(scope):
        for j, v in enumerate(row):
            c = sc.cell(row=4 + i, column=1 + j, value=v); c.alignment = WRAP; c.border = BOX
            if j == 0: c.font = BOLD
        sc.row_dimensions[4 + i].height = 60
    for col, w in zip('ABCD', (24, 46, 40, 40)): sc.column_dimensions[col].width = w
    sc['A10'] = f'근거: 리서치/시뮬레이션/{R_BLK}.md, 리서치/{R_REP}.md, 리서치/반복매출 구조 설계 2026-12-03.md, 리서치/커머스 대 반복매출 2026-12-03.md'; sc['A10'].font = GREY

    # ---------------- 측정할 숫자
    ms = wb.create_sheet('측정할 숫자')
    ms['A1'] = 'BM을 가르는 숫자 (MVP·2단계에서 먼저 잴 것)'; ms['A1'].font = TITLE
    hdr(ms, 3, ['숫자', '지금 가정', '틀리면', '재는 방법'])
    meas = [
        ('자체 유입 중 유료 광고 비중(확보비)', '50%, 1건 확보비 약 18.5만 원(흑자 조건 25%)', '광고 유입 1건은 계속 손해', '채널별 유입 기록(광고·SNS·커뮤니티), 준비형 키워드 클릭당 단가 조회'),
        ('제휴 채널 비중·제휴처 1곳당 연 이사 건수', '기본 50%, 흑자 조건 80%(3년 차, 제휴처 96곳)', '광고 유입 1건은 확보비를 못 넘어 적자 지속', '중개사·관리회사·건설사 3~5곳 실제 제안, 소개 대가 조건'),
        ('매니저 1명 월 처리 건수', '자동화 0% 20건, 3년 차 실효 33건(흑자 조건 80건)', '매니저비가 이사 1건 매출을 넘음', 'MVP 10~15가구 건당 시간 기록'),
        ("'일정 전체 관리 이용료' 결제 비율·가격", '20% × 2만 원(시험가 1만~3만 원)', '② 수익원이 0에 가까움(국내외 소비자 기본 이용료 사례 없음)', 'MVP 결제율, 1만·2만·3만 원 가격 시험. 화물법 대리 해당 여부 국토부 질의'),
        ('관리 연결 전환율·이탈률', '이사 고객 10%, 월 2% 이탈', '반복매출(멤버십)이 작음', '입주 6개월 재문의율, 12개월 실제 재구매(의향 아님)'),
        ('업체 월 멤버십 가격', '관리 업체 월 9.9만 원(연 240건), 이사 업체 월 15만 원(연 120건)', '업체가 안 냄', '세척·방역·이사 업체 5곳씩 인터뷰. 이사 업체 요금은 이용요금 신고 대상'),
        ('인터넷 가입 연결 몫', '이용 40% × 5만 원', '③ 수익원 0~2배', '통신사 대리점·렌탈사 제휴 조건, 이전 설치도 수수료가 있는지'),
        ('이사 업체 월 구독의 이용요금 인정 여부', '월 15만 원, 계약 건수 무관', '이사 업체 매출 0', '국토부 질의(제34조의6·7), 하위법령 입법예고 확인'),
        ('커머스 연결 주문 비율·수수료', '2년 차부터 40% × 74만 원 × 3%', '작아서 결과에 영향 작음', '판매사 제휴 조건, 이사 1건당 연결 주문 수'),
    ]
    for i, row in enumerate(meas):
        for j, v in enumerate(row):
            c = ms.cell(row=4 + i, column=1 + j, value=v); c.alignment = WRAP; c.border = BOX
    for col, w in zip('ABCD', (34, 40, 30, 46)): ms.column_dimensions[col].width = w

    # ---------------- 변경 이력
    ch_ = wb.create_sheet('변경 이력')
    ch_['A1'] = 'v4 변경 이력'; ch_['A1'].font = TITLE
    changes = [
        ('확정 논리 반영(2026-12-03)', '수익원을 ① 업체 연결 수수료(청소·인테리어 부분 시공·에어컨 설치 + 관리 연결 10%, 1년 차 하반기부터) ② 소비자 일정 전체 관리 이용료(20% × 시험가 2만 원) ③ 인터넷 가입 연결(40% × 5만 원) ④ 업체 월 멤버십(관리 업체 9.9만 원·이사 업체 15만 원, 2년 차부터, 기본값) ⑤ 커머스 제휴(2년 차부터 3%, 목록 74만 원)로 바꿈. 법적 제약(과금 법적 범위 2026-12-03): 이사 업체 건당 정액 6만 원 삭제, 운송플랫폼 등록·신고 대응 비용 연 1,000만 원 추가. 보험·매물 0. 시나리오를 보수/기본 → 기본/흑자 조건으로. 고객 확보비를 자체 유입·제휴 유입으로 나누고 제휴 소개 대가(1건 1만 원) 추가. 이사 1건 계산서·민감도 시트 추가'),
        ('뺀 것(2026-12-03)', '확장 축 스위치와 비교 블록, 정기 청소(1회 공헌이익 0원 안팎, 확장 단계별 흑자 구조 2026-12-03), 커머스 목록 200만·300만 원 확대 가정, 입점 판매 처음 값 예 → 아니오'),
        ('사용자 직접 수정 대조(2026-12-03)', '저장본에서 처음 값과 다른 16칸: 회원가입→계획 30%, 유료 광고 비중 50%, 월 고정비 200만 원, 제휴처 이용료 아니오는 처음 값으로 옮김. 자동화율 100%(6칸)·고정 인력 0명(6칸)은 원칙(인건비 0명·자동화 100% 금지)에 따라 옮기지 않고 4·5·6명, 0·20·40%로 둠'),
        ('11-29까지', '커머스 입점 수수료 단계, 재구매, PG 구간 자동, 공헌이익 2단계, 시나리오 드롭다운, 보고 양식, 회원·MAU 등(이전 이력은 git 기록)'),
    ]
    hdr(ch_, 3, ['바뀐 곳', '내용'])
    for i, (a, b) in enumerate(changes):
        ch_.cell(row=4 + i, column=1, value=a).border = BOX
        c = ch_.cell(row=4 + i, column=2, value=b); c.alignment = WRAP; c.border = BOX
    ch_.column_dimensions['A'].width = 24
    ch_.column_dimensions['B'].width = 110

    report_sheets(wb, R, N, SENS)
    wb.save(out)
    if names_out:
        json.dump({'name': N, 'yname': yname, 'R': R}, open(names_out, 'w', encoding='utf-8'), ensure_ascii=False)
    print('saved', out)


if __name__ == '__main__':
    build(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 and sys.argv[2] != '-' else None,
          sys.argv[3] if len(sys.argv) > 3 else None)
