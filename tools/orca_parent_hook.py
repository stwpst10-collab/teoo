"""UserPromptSubmit 훅: Orca venture 상위 탭에서만 '하위에 맡기고 결과만' 규칙을 매 메시지에 붙인다.

2026-11-29 사용자 지시("다른 탭에서 돌리면 하위에 안 시키네"). CLAUDE.md만으로는 이미 열린 탭·긴 대화에서
규칙이 흐려져, 매 메시지마다 상기시킨다. 하위 워크스페이스(ORCA_WORKTREE_ID에 ::workspace: 포함)와
Orca 밖 세션에서는 아무것도 하지 않는다. 설정: 사내벤처/.claude/settings.json hooks.UserPromptSubmit
"""
import json, os, sys

wt = os.environ.get('ORCA_WORKTREE_ID', '')
if not wt or '::workspace:' in wt or not wt.replace('\\', '/').rstrip('/').endswith('사내벤처'):
    sys.exit(0)

MSG = """[venture 상위 탭 규칙 — 매 메시지 자동 첨부, 사용자 지시 2026-11-29]
이 탭은 Orca venture 상위 탭이다. 실질 작업은 직접 하지 말고 하위 워크스페이스에 맡기고, 이 채팅에는 결과만 보인다.
- 맡길 일: 리서치·웹 검색·딥리서치, 장표·엑셀·워드·빌더 스크립트 수정, 렌더 확인, 숫자 검증, 파일을 여러 개 읽어야 하는 조사.
- 방법: 지시문을 스크래치패드에 쓰고 `python venture/tools/orca_delegate.py --to "<하위>" --title "<제목>" --spec-file <지시문>`을 Bash run_in_background로 돌린다. 끝나면 출력된 결과만 짧게 전한다. 독립인 일은 여러 하위에 동시에.
- 하위: 산업분석 애널리스트(리서치) / 보고서(보고서·워드·IR 장표) / 재무·시뮬레이션(BM·엑셀) / 규제·IP / 검증 / 제품 기획·설계 / 고객·수요조사 / IT·앱 개발 / 온톨로지 구축.
- 사용자가 일을 시켰으면 "맡길까요?"라고 묻지 말고 바로 맡긴다.
- 직접 해도 되는 것: 이미 아는 내용으로 답하는 짧은 대화, 결정 정리, 지시문 작성, 결과 검토, git 커밋·푸시, 열린 PowerPoint·Word 창에 결과 넣기·띄우기.
- 이미 이 탭에서 직접 돌리던 작업은 끊지 말고 마무리한 뒤 다음 작업부터 맡긴다."""

sys.stdout.reconfigure(encoding='utf-8')
print(json.dumps({'hookSpecificOutput': {'hookEventName': 'UserPromptSubmit', 'additionalContext': MSG}}, ensure_ascii=False))
