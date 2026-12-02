"""상위 탭이 일을 Orca 하위 워크스페이스에 맡기고, 끝나면 결과 요약만 출력한다.

상위 채팅에는 과정이 아니라 결과만 남기기 위한 도구(2026-11-29 사용자 지시).
사용:
  python tools/orca_delegate.py --to "산업분석 애널리스트" --title "오늘의집 매출 구성" --spec-file 지시.md
  python tools/orca_delegate.py --to 보고서 --title "IR 덱 5쪽 수정" --spec "..." --timeout-min 90
하위 이름: 산업분석 애널리스트, 보고서, 규제·IP, 재무·시뮬레이션, 검증, 제품 기획·설계, 고객·수요조사, IT·앱 개발, 온톨로지 구축
상위 탭에서는 이 명령을 백그라운드로 돌리고, 끝나면 출력(결과 요약)만 사용자에게 전한다.
"""
import argparse, json, subprocess, sys, tempfile, os

FOOTER = """

---
[하위 작업 규칙 — 상위 탭이 붙임]
- 이 작업은 상위 탭이 맡긴 것이다. 사용자에게 되묻지 말고 끝까지 진행한다. 결정이 꼭 필요하면 합리적인 기본값으로 진행하고 결과에 적는다.
- venture/CLAUDE.md, 00-운영/장표 작업 기준.md, 00-운영/보고서 워드 작업 기준.md 중 해당하는 기준을 따른다.
- PowerPoint·Word는 사용자가 열어 둔 창을 닫지 않는다. 렌더할 때 app.Quit() 금지, 내가 연 사본만 Close().
- git 커밋·푸시는 하지 않는다(상위 탭이 한다).
- 끝나면 아래 형식의 결과를 파일로 써서 `orca orchestration send --type worker_done --subject "{title}" --body-file <그 파일>` 로 보낸다:
  ## 결과
  (사용자에게 보여 줄 3~8줄 요약: 무엇을 했고, 핵심 숫자·결론, 남은 결정)
  ## 바뀐 파일
  (경로 목록)
"""

def orca(args):
    r = subprocess.run(['orca'] + args, capture_output=True, text=True, encoding='utf-8')
    if r.returncode != 0:
        sys.exit(f'orca 실패: {" ".join(args[:3])}\n{r.stderr.strip() or r.stdout.strip()}')
    return r.stdout

def main():
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass
    ap = argparse.ArgumentParser()
    ap.add_argument('--to', required=True, help='하위 워크스페이스 이름')
    ap.add_argument('--title', required=True)
    g = ap.add_mutually_exclusive_group(required=True)
    g.add_argument('--spec'); g.add_argument('--spec-file')
    ap.add_argument('--timeout-min', type=int, default=60)
    a = ap.parse_args()
    spec = a.spec if a.spec is not None else open(a.spec_file, encoding='utf-8').read()
    spec += FOOTER.replace('{title}', a.title)
    with tempfile.NamedTemporaryFile('w', suffix='.md', delete=False, encoding='utf-8') as f:
        f.write(spec); spec_path = f.name
    out = orca(['orchestration', 'worker-start', '--spec-file', spec_path, '--worktree', f'name:{a.to}',
                '--agent', 'claude', '--task-title', a.title, '--json'])
    os.unlink(spec_path)
    try:
        info = json.loads(out)
    except Exception:
        info = {}
    res = json.dumps(info, ensure_ascii=False)
    # 결과 대기: 이 작업(taskId)의 worker_done만 골라 출력한다.
    # (check --wait는 아무 worker_done이나 먼저 가져가 다른 작업 결과와 섞였음 → --all 폴링으로 바꿈, 2026-12-03)
    import re, time
    m = re.search(r'task_[0-9a-f]+', out)
    task_id = m.group(0) if m else None
    deadline = time.time() + a.timeout_min * 60
    while time.time() < deadline:
        raw = orca(['orchestration', 'check', '--all', '--types', 'worker_done', '--json'])
        try:
            data = json.loads(raw.strip().splitlines()[-1])
        except Exception:
            data = {}
        msgs = data.get('result', {}).get('messages') or data.get('messages') or []
        for msg in msgs:
            pid = (msg.get('payload') or {}).get('taskId')
            if (task_id and pid == task_id) or (not task_id and msg.get('subject') == a.title):
                print(f"[{a.to}] {msg.get('subject', a.title)}\n{msg.get('body', '')}")
                return
        time.sleep(20)
    print(f'[{a.to}] 시간 안에 결과가 오지 않음. 하위 탭에서 진행 상황 확인 필요.\n시작 정보: {res[:300]}')

if __name__ == '__main__':
    main()
