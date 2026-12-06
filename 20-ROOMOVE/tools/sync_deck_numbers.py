"""엑셀 BM ↔ IR 덱 숫자 연동·점검 도구 (2026-12-06)

엑셀 BM(진실의 원천)을 바꾸고 저장한 뒤 이 도구를 돌리면, PowerPoint 창에 열린 IR 덱의
숫자 칸이 엑셀 값으로 한 번에 맞춰진다. 어떤 도형이 어떤 엑셀 칸을 쓰는지는
`deck_numbers_map.json`에 있고, 덱 도형은 PowerPoint 태그(NUM=<키>)로 찾는다
(태그가 없으면 JSON의 도형 이름으로 찾고 태그를 다시 단다).

사용법 (venture/20-ROOMOVE 에서):
  python tools/sync_deck_numbers.py --check          # 어긋난 숫자 + 매핑 안 된 숫자 경고 목록
  python tools/sync_deck_numbers.py --apply          # 매핑된 숫자를 엑셀 값으로 바꾸고 그래프 다시 그림, 저장
  python tools/sync_deck_numbers.py --apply --render 28 33 38   # 바꾼 뒤 장 PNG 저장(산출물/charts/deck_sync/)
  python tools/sync_deck_numbers.py --values         # 엑셀에서 읽은 값과 표시 형식만 출력

규칙
- 엑셀은 읽기만 한다. BM 엑셀이 Excel 창에 열려 있으면 그 창의 값(저장 안 된 수정 포함)을 COM으로 읽고,
  열려 있지 않으면 저장된 파일(openpyxl data_only)을 읽는다. --from-file 로 저장 값을 강제. 엑셀을 저장·닫지 않는다.
- 구글 슬라이드 왕복으로 태그·도형 이름이 바뀌어도 찾도록: 장은 태그 NUMSLIDE → SlideID → 제목 글(match),
  도형은 태그 NUM → 도형 이름 → 장 안 도형 순서(order) 순으로 찾는다. --record 로 지금 순서·제목을 JSON에 적어 둔다.
- 덱은 열려 있는 PowerPoint 창을 파일 경로 모니커로 잡는다(다른 PowerPoint 인스턴스를 잡지 않게).
  열려 있지 않으면 파일을 열어 고치고 저장한 뒤 그 사본만 닫는다.
- 글자만 바꾼다: 기존 글과 새 글의 앞뒤 공통 부분을 남기고 가운데 바뀐 글자만 교체(서식 유지).
- 그래프(33장 매출 면적)는 꼭짓점 위치만 옮기고, 라벨·점선은 꼭짓점과의 간격을 유지해 따라 움직인다.
- 값에 "fallback"(기존 칸으로 같은 값을 내는 식)을 두면, 그 엑셀 칸이 아직 비어 있을 때 대체 계산을 쓰고 경고만 낸다.
- 폭포 그래프(30장 이사 1건 공헌이익): kind "vbar"는 막대 위 끝·높이(base − k×값), kind "ypos"는 라벨·연결선 위 끝을 맞춘다.
- 매핑 키 추가: JSON "values"에 엑셀 칸(또는 다른 값으로 계산하는 expr)을 넣고, "shapes"에 도형 태그와
  템플릿("{키|형식}")을 넣은 뒤, 덱 도형에 태그 NUM=<도형 키>를 단다(--tag 로 이름 기준 일괄 태그).
- 숫자처럼 보이지만 BM이 아닌 글(시장 통계·리서치 인용)은 도형 태그 NUMSKIP=1 또는
  JSON "non_bm_slides"(SlideID)로 경고에서 뺀다.
"""
import argparse
import json
import os
import re
import sys
import time
from decimal import Decimal, ROUND_HALF_UP

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)  # venture/20-ROOMOVE
MAP_PATH = os.path.join(HERE, 'deck_numbers_map.json')
MINUS = '−'
NUM_PAT = re.compile(r'\d[\d,.]*\s*(억|만|%|건|천|명|가구|배|원)')

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')


# ---------------- 표시 형식 ----------------
def rnd(v, nd=0):
    q = Decimal(1).scaleb(-nd)
    return float(Decimal(str(v)).quantize(q, rounding=ROUND_HALF_UP))


def _num(v, nd):
    s = f'{rnd(abs(v), nd):,.{nd}f}'
    return (MINUS + s) if rnd(v, nd) < 0 else s


def f_f1(v):            # 표 칸 1자리: 0.2 / −4.4
    return v if isinstance(v, str) else _num(v, 1)


def f_f1dash(v):        # 0이면 –
    return '–' if not isinstance(v, str) and abs(v) < 1e-12 else f_f1(v)


def f_cnt(v):           # 12,474
    return '–' if abs(v) < 1e-12 else _num(v, 0)


def f_eok(v):           # 0.2억 / 2.4억 / 26억 / 149억 (10억 미만은 소수 1자리)
    if abs(v) < 1e-12:
        return '–'
    return (_num(v, 1) if abs(v) < 10 else _num(v, 0)) + '억'


def f_cnt100(v):        # 3510 → 3,500 (백 단위 반올림)
    return _num(rnd(v, -2), 0)


def f_man(v):           # 154 / 1,386 / 1.2만
    if abs(v) < 10000:
        return _num(v, 0)
    return _num(v / 10000, 1) + '만'


def f_yak(v):           # – / 약 170 / 약 7천 / 약 2.2만
    if abs(v) < 1e-12:
        return '–'
    if v < 1000:
        return '약 ' + _num(rnd(v, -1), 0)
    if v < 10000:
        return f'약 {_num(v / 1000, 0)}천'
    return f'약 {_num(v / 10000, 1)}만'


def f_pct0(v):          # 0.283 → 28 (기호는 템플릿에)
    return v if isinstance(v, str) else _num(v * 100, 0)


def f_pct1(v):          # 0.025 → 2.5 (기호는 템플릿에)
    return v if isinstance(v, str) else _num(v * 100, 1)


def f_growth(v):        # 10.80 → 1,080 / '–'
    return v if isinstance(v, str) else _num(v * 100, 0)


def f_man1(v):          # 111600 → 11.2
    return _num(v / 10000, 1)


def f_man0(v):          # 20000 → 2
    return _num(v / 10000, 0)


def f_int(v):
    return _num(v, 0)


def f_inv(v):           # 0.2 → 5 (5명 중 1명)
    return _num(1 / v, 0)


def f_profit(v):        # 흑자/적자
    return '흑자' if v > 0 else '적자'


def f_turn(v):          # 흑자 전환 / 적자
    return '흑자 전환' if v > 0 else '적자'


FMT = {k[2:]: f for k, f in globals().items() if k.startswith('f_') and callable(f)}
TPL = re.compile(r'\{(\w+)\|(\w+)\}')


def render(tpl, vals):
    def sub(m):
        key, fmt = m.group(1), m.group(2)
        if key not in vals:
            raise KeyError(f'값 키 없음: {key}')
        if fmt not in FMT:
            raise KeyError(f'형식 없음: {fmt}')
        return FMT[fmt](vals[key])
    return TPL.sub(sub, tpl)


# ---------------- 엑셀 ----------------
def _finish_values(cfg, vals, pending):
    for key in pending:
        spec = cfg['values'][key]
        vals[key] = eval(spec['fallback'], {'__builtins__': {}, 'max': max, 'min': min}, dict(vals))
    if pending:
        print(f'(주의) 엑셀 칸이 비어 대체 계산을 쓴 값 {len(pending)}개: ' + ', '.join(
            f'{k}({cfg["values"][k]["cell"]})' for k in pending), file=sys.stderr)
    for key, spec in cfg['values'].items():   # 계산 값(앞의 값만 씀)
        if 'expr' in spec:
            vals[key] = eval(spec['expr'], {'__builtins__': {}, 'max': max, 'min': min}, dict(vals))
    return vals


def _read_cells(cfg, get):
    vals, pending = {}, []
    for key, spec in cfg['values'].items():
        if 'cell' in spec:
            v = get(spec['sheet'], spec['cell'])
            if v is None:
                if 'fallback' in spec:   # 새 엑셀 칸이 아직 없는 동안: 기존 칸으로 같은 값을 계산(경고 출력)
                    pending.append(key)
                    continue
                raise ValueError(f'{key}: {spec["sheet"]}!{spec["cell"]} 값이 비었음')
            vals[key] = v
    return _finish_values(cfg, vals, pending)


def open_workbook(cfg):
    """Excel 창에 열려 있는 BM 통합문서(저장 안 된 값 포함). 없으면 None. 읽기만 한다."""
    try:
        import win32com.client
        xl = win32com.client.GetActiveObject('Excel.Application')
    except Exception:
        return None
    name = os.path.basename(cfg['excel']).lower()
    for wb in xl.Workbooks:
        if wb.Name.lower() == name:
            return wb
    return None


def load_values(cfg, source='auto'):
    """source: auto(열린 Excel 우선, 없으면 저장된 파일) / open / file.
    열린 Excel에서는 Range.Value(화면에 보이는 계산값, 저장 안 된 수정 포함)를 읽기만 한다."""
    if source in ('auto', 'open'):
        wb = open_workbook(cfg)
        if wb is not None:
            print(f'(엑셀 원천) 열린 Excel 창: {wb.Name} · 저장 상태 Saved={wb.Saved}', file=sys.stderr)
            return _read_cells(cfg, lambda sh, c: com_retry(lambda: wb.Worksheets(sh).Range(c).Value))
        if source == 'open':
            raise RuntimeError('Excel 창에 BM 엑셀이 열려 있지 않음')
    import openpyxl
    path = os.path.join(ROOT, cfg['excel'])
    print(f'(엑셀 원천) 저장된 파일: {cfg["excel"]} (마지막 저장 값)', file=sys.stderr)
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        return _read_cells(cfg, lambda sh, c: wb[sh][c].value)
    finally:
        wb.close()


# ---------------- PowerPoint ----------------
def com_retry(fn, tries=20):
    import pywintypes
    for i in range(tries):
        try:
            return fn()
        except pywintypes.com_error as e:
            if e.hresult in (-2147418111, -2147417846) and i < tries - 1:  # RPC_E_CALL_REJECTED / SERVERCALL_RETRYLATER
                time.sleep(0.5)
                continue
            raise


def open_deck(cfg):
    import win32com.client
    path = os.path.normpath(os.path.join(ROOT, cfg['deck']))
    # 파일 모니커(= PS의 BindToMoniker): 열린 창이 있으면 그 문서를, 없으면 창 없이 연 문서를 준다.
    # GetActiveObject('PowerPoint.Application')는 다른 인스턴스를 잡을 수 있어 쓰지 않는다.
    pres = com_retry(lambda: win32com.client.GetObject(path))
    opened_here = com_retry(lambda: pres.Windows.Count) == 0
    return pres, opened_here


def iter_shapes(shapes):
    for s in shapes:
        yield s
        if s.Type == 6:
            yield from iter_shapes(s.GroupItems)


def tag(obj, name):
    try:
        return obj.Tags(name) or ''
    except Exception:
        return ''


def _texts(slide):
    out = []
    for s in iter_shapes(slide.Shapes):
        try:
            if s.HasTextFrame and s.TextFrame.HasText:
                out.append(s.TextFrame.TextRange.Text.strip())
        except Exception:
            pass
    return out


def slide_title(slide):
    """맨 위에 있는 글 상자(제목) 글. --record 에서 장 찾기 대체 규칙용으로 적어 둔다."""
    best = None
    for s in slide.Shapes:
        try:
            if s.HasTextFrame and s.TextFrame.HasText and s.TextFrame.TextRange.Text.strip():
                if best is None or (s.Top, s.Left) < (best.Top, best.Left):
                    best = s
        except Exception:
            pass
    return best.TextFrame.TextRange.Text.strip() if best is not None else ''


def find_slides(pres, cfg):
    out = {}
    for key, spec in cfg['slides'].items():
        hit = None
        for sl in pres.Slides:
            if tag(sl, 'NUMSLIDE') == key:
                hit = sl
                break
        if hit is None:
            for sl in pres.Slides:
                if sl.SlideID == spec['slide_id']:
                    hit = sl
                    sl.Tags.Add('NUMSLIDE', key)
                    print(f'  (장 태그 다시 닮: {key} → {sl.SlideIndex}장)')
                    break
        if hit is None and spec.get('match'):   # 구글 왕복으로 태그·SlideID가 바뀐 경우: 제목 글로
            cands = [sl for sl in pres.Slides if spec['match'] in _texts(sl)]
            if len(cands) == 1:
                hit = cands[0]
                hit.Tags.Add('NUMSLIDE', key)
                print(f'  (제목 "{spec["match"]}"으로 장 찾음: {key} → {hit.SlideIndex}장, 태그 다시 닮)')
            elif len(cands) > 1:
                raise RuntimeError(f'제목 "{spec["match"]}" 장이 {len(cands)}개: ' +
                                   ', '.join(str(c.SlideIndex) for c in cands) + ' (NUMSLIDE 태그로 지정)')
        if hit is None:
            raise RuntimeError(f'장을 못 찾음: {key} (태그 NUMSLIDE={key}, SlideID {spec["slide_id"]}, 제목 {spec.get("match")!r})')
        out[key] = hit
    return out


_INDEX = {}
ORDER = {}   # 도형 키 → 장 안 도형 순서(iter_shapes 순서, 0부터). JSON의 "order"


def _index(slide):
    sid = slide.SlideID
    if sid not in _INDEX:
        by_tag, by_name, seq = {}, {}, []
        for s in iter_shapes(slide.Shapes):
            t = tag(s, 'NUM')
            if t:
                by_tag[t] = s
            by_name.setdefault(s.Name, s)
            seq.append(s)
        _INDEX[sid] = (by_tag, by_name, seq)
    return _INDEX[sid]


def find_shape(slide, key, name):
    by_tag, by_name, seq = _index(slide)
    if key in by_tag:
        return by_tag[key]
    if name in by_name:
        s = by_name[name]
        s.Tags.Add('NUM', key)
        by_tag[key] = s
        print(f'  (도형 태그 다시 닮: {key} ← {name})')
        return s
    o = ORDER.get(key)
    if o is not None and o < len(seq):   # 구글 왕복으로 이름이 바뀐 경우: 도형 순서로
        s = seq[o]
        s.Tags.Add('NUM', key)
        by_tag[key] = s
        print(f'  (도형 순서 {o}번으로 찾음, 태그 다시 닮: {key} ← {s.Name}) 결과를 눈으로 확인할 것')
        return s
    raise RuntimeError(f'{slide.SlideIndex}장에서 도형을 못 찾음: NUM={key} / 이름 {name} / 순서 {o}')


def record(cfg, pres, map_path):
    """지금 덱에서 각 매핑 도형의 순서·이름과 장 제목을 JSON에 적어 둔다(대체 규칙용)."""
    slides = find_slides(pres, cfg)
    for key, sl in slides.items():
        cfg['slides'][key]['match'] = slide_title(sl)
    items = list(cfg['shapes'])
    for e in cfg['shapes']:
        if e.get('kind') == 'bar':
            items.append({'slide': e['slide'], 'tag': e['track_tag'], 'name': e['track_name'], '_track_of': e})
    for a in cfg.get('areas', []):
        items += [dict(x, slide=a['slide']) for x in a['series'] + a.get('follow', [])]
    orders = cfg.setdefault('order', {})
    for e in items:
        sl = slides[e['slide']]
        s = find_shape(sl, e['tag'], e['name'])
        seq = _index(sl)[2]
        orders[e['tag']] = next(i for i, x in enumerate(seq) if x.Id == s.Id)
    json.dump(cfg, open(map_path, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print(f'기록: 장 {len(slides)}개 제목, 도형 {len(orders)}개 순서 → {map_path}')


def text_of(s):
    return s.TextFrame.TextRange.Text


def replace_text(s, new):
    """앞뒤 공통 부분은 두고 바뀐 가운데 글자만 교체(글자 서식 유지)."""
    old = text_of(s)
    if old == new:
        return False
    i = 0
    while i < min(len(old), len(new)) and old[i] == new[i]:
        i += 1
    j = 0
    while j < min(len(old), len(new)) - i and old[-1 - j] == new[-1 - j]:
        j += 1
    tr = s.TextFrame.TextRange
    mid_new = new[i:len(new) - j]
    old_len = len(old) - i - j
    if old_len > 0:
        tr.Characters(i + 1, old_len).Text = mid_new
    else:
        tr.Characters(i, 1).InsertAfter(mid_new) if i > 0 else tr.Characters(1, 1).InsertBefore(mid_new)
    if text_of(s) != new:   # 안전장치
        raise RuntimeError(f'글자 교체 실패: {old!r} → {new!r} (결과 {text_of(s)!r})')
    return True


def area_points(spec, vals):
    """누적 면적의 꼭짓점 y(연도별). 위 시리즈일수록 앞 시리즈를 더함."""
    out = {}
    k = spec['k']
    if 'top_y' in spec:   # 자동 축척: 가장 큰 누적 값이 top_y에 닿게(엑셀 규모가 바뀌어도 그래프 높이 유지)
        tot = [sum(vals[ser['keys'][i]] for ser in spec['series']) for i in range(len(spec['x']))]
        if max(tot) > 0:
            k = (spec['base'] - spec['top_y']) / max(tot)
    acc = [0.0] * len(spec['x'])
    for ser in spec['series']:
        acc = [a + vals[kk] for a, kk in zip(acc, ser['keys'])]
        out[ser['tag']] = [spec['base'] - a * k for a in acc]
    return out


# ---------------- 점검·반영 ----------------
def run(cfg, vals, pres, apply, scan_all=False):
    ORDER.update(cfg.get('order', {}))
    slides = find_slides(pres, cfg)
    diffs, changed = [], []
    mapped_ids = set()

    for e in cfg['shapes']:
        sl = slides[e['slide']]
        s = find_shape(sl, e['tag'], e['name'])
        mapped_ids.add((sl.SlideID, s.Id))
        kind = e.get('kind', 'text')
        if kind == 'text':
            want = render(e['text'], vals)
            have = text_of(s)
            if have != want:
                diffs.append((sl.SlideIndex, e['tag'], have, want))
                if apply:
                    replace_text(s, want)
                    changed.append((sl.SlideIndex, e['tag'], have, want))
        elif kind == 'bar':
            track = find_shape(sl, e['track_tag'], e['track_name'])
            mapped_ids.add((sl.SlideID, track.Id))
            want = max(0.75, vals[e['value']] * track.Width)
            if abs(s.Width - want) > 0.6:
                diffs.append((sl.SlideIndex, e['tag'], f'폭 {s.Width:.1f}', f'폭 {want:.1f}'))
                if apply:
                    old_w = s.Width
                    s.LockAspectRatio = 0
                    s.Width = want
                    changed.append((sl.SlideIndex, e['tag'], f'폭 {old_w:.1f}', f'폭 {want:.1f}'))
        elif kind == 'vbar':   # 세로 막대(폭포 그래프): 위 끝 = base − k×top, 높이 = k×(top − bottom)
            top_v = vals[e['top']]
            bot_v = vals[e['bottom']] if e.get('bottom') else 0
            want_t = e['base'] - e['k'] * top_v
            want_h = max(1.0, e['k'] * (top_v - bot_v))
            if abs(s.Top - want_t) > 0.6 or abs(s.Height - want_h) > 0.6:
                diffs.append((sl.SlideIndex, e['tag'], f'위 {s.Top:.1f} 높이 {s.Height:.1f}',
                              f'위 {want_t:.1f} 높이 {want_h:.1f}'))
                if apply:
                    s.LockAspectRatio = 0
                    s.Top, s.Height = want_t, want_h
                    changed.append((sl.SlideIndex, e['tag'], '세로 막대', f'위 {want_t:.1f} 높이 {want_h:.1f}'))
        elif kind == 'ypos':   # 라벨·연결선: 위 끝 = base − k×value + offset
            want_t = e['base'] - e['k'] * vals[e['value']] + e.get('offset', 0)
            if abs(s.Top - want_t) > 0.6:
                diffs.append((sl.SlideIndex, e['tag'], f'위 {s.Top:.1f}', f'위 {want_t:.1f}'))
                if apply:
                    old_t = s.Top
                    s.Top = want_t
                    changed.append((sl.SlideIndex, e['tag'], f'위 {old_t:.1f}', f'위 {want_t:.1f}'))

    for a in cfg.get('areas', []):
        sl = slides[a['slide']]
        pts = area_points(a, vals)
        node_y = {}
        for ser in a['series']:
            s = find_shape(sl, ser['tag'], ser['name'])
            mapped_ids.add((sl.SlideID, s.Id))
            nd = s.Nodes
            cur = [nd.Item(n).Points[0][1] for n in ser['nodes']]
            node_y[ser['tag']] = cur
            bad = [i for i, (c, w) in enumerate(zip(cur, pts[ser['tag']])) if abs(c - w) > 0.6]
            if bad:
                diffs.append((sl.SlideIndex, ser['tag'], '꼭짓점 y ' + ', '.join(f'{c:.1f}' for c in cur),
                              '꼭짓점 y ' + ', '.join(f'{w:.1f}' for w in pts[ser['tag']])))
                if apply:
                    for n, x, y in zip(ser['nodes'], a['x'], pts[ser['tag']]):
                        nd.SetPosition(n, x, y)
                    changed.append((sl.SlideIndex, ser['tag'], '면적 그래프', '꼭짓점 다시 그림'))
        for f in a.get('follow', []):   # 라벨·점선: 꼭짓점과의 간격 유지
            s = find_shape(sl, f['tag'], f['name'])
            mapped_ids.add((sl.SlideID, s.Id))
            y = pts[f['series']][f['i']]
            if f['edge'] == 'top':
                want, have = y + f['offset'], s.Top
            else:  # bottom: 위 끝은 두고 아래 끝만
                want, have = y + f['offset'], s.Top + s.Height
            if abs(have - want) > 0.6:
                diffs.append((sl.SlideIndex, f['tag'], f'{f["edge"]} {have:.1f}', f'{f["edge"]} {want:.1f}'))
                if apply:
                    if f['edge'] == 'top':
                        s.Top = want
                    else:
                        s.Height = max(1, want - s.Top)
                    changed.append((sl.SlideIndex, f['tag'], f'{f["edge"]} {have:.1f}', f'{f["edge"]} {want:.1f}'))

    # 매핑 안 된 숫자처럼 보이는 글
    skip_ids = {d['slide_id'] for d in cfg.get('non_bm_slides', [])}
    warn, skipped = [], {}
    for sl in pres.Slides:
        if sl.SlideID in skip_ids and not scan_all:
            skipped[sl.SlideIndex] = '건너뜀'
            continue
        for s in iter_shapes(sl.Shapes):
            if (sl.SlideID, s.Id) in mapped_ids or tag(s, 'NUMSKIP') or s.Type == 6:
                continue
            try:
                if not (s.HasTextFrame and s.TextFrame.HasText):
                    continue
                t = text_of(s)
            except Exception:
                continue
            if NUM_PAT.search(t):
                if sl.SlideID in skip_ids:
                    skipped[sl.SlideIndex] = skipped.get(sl.SlideIndex, 0) + 1  # --all 일 때 개수
                else:
                    warn.append((sl.SlideIndex, s.Name, t.replace('\r', ' / ')[:110]))
    return diffs, changed, warn, skipped


def main():
    ap = argparse.ArgumentParser(description='엑셀 BM ↔ IR 덱 숫자 연동·점검')
    g = ap.add_mutually_exclusive_group(required=True)
    g.add_argument('--check', action='store_true')
    g.add_argument('--apply', action='store_true')
    g.add_argument('--values', action='store_true')
    g.add_argument('--record', action='store_true', help='도형 순서·장 제목을 JSON에 기록(구글 왕복 대비)')
    ap.add_argument('--render', nargs='*', type=int, help='PNG로 뽑을 장 번호')
    ap.add_argument('--map', default=MAP_PATH)
    ap.add_argument('--all', action='store_true', help='BM 아닌 장(non_bm_slides)도 숫자 글 개수를 셈')
    ap.add_argument('--from-file', action='store_true', help='열린 Excel 대신 저장된 엑셀 파일 값을 씀')
    args = ap.parse_args()

    cfg = json.load(open(args.map, encoding='utf-8'))
    if args.record:
        pres, opened_here = open_deck(cfg)
        try:
            record(cfg, pres, args.map)
        finally:
            if opened_here:
                pres.Close()
        return 0
    vals = load_values(cfg, 'file' if args.from_file else 'auto')
    if args.values:
        for k, v in vals.items():
            print(f'{k:22s} {v}')
        return 0

    pres, opened_here = open_deck(cfg)
    try:
        diffs, changed, warn, skipped = run(cfg, vals, pres, apply=args.apply, scan_all=args.all)
        n_map = len(cfg['shapes']) + sum(len(a['series']) + len(a.get('follow', [])) for a in cfg.get('areas', []))
        print(f'엑셀: {cfg["excel"]}\n덱: {cfg["deck"]}\n매핑 {n_map}개 (텍스트·막대 {len(cfg["shapes"])}, 그래프 요소 {n_map - len(cfg["shapes"])})')
        if args.apply:
            print(f'\n[반영] {len(changed)}곳 바꿈')
            for sl, k, a, b in changed:
                print(f'  {sl}장 {k}: {a!r} → {b!r}')
            if changed:
                com_retry(lambda: pres.Save())
                print('  저장함')
            diffs, _, warn, skipped = run(cfg, vals, pres, apply=False, scan_all=args.all)
        print(f'\n[불일치] {len(diffs)}곳')
        for sl, k, a, b in diffs:
            print(f'  {sl}장 {k}: 덱 {a!r} / 엑셀 {b!r}')
        if args.all:
            note = 'BM 아닌 장은 개수만: ' + ', '.join(f'{k}장 {v}' for k, v in sorted(skipped.items()))
        else:
            note = f'BM 아닌 장 {len(skipped)}개는 건너뜀, --all 로 셈'
        print(f'\n[매핑 안 된 숫자 글] {len(warn)}곳 ({note})')
        for sl, n, t in warn:
            print(f'  {sl}장 [{n}] {t}')
        if args.render:
            out = os.path.join(ROOT, '산출물', 'charts', 'deck_sync')
            os.makedirs(out, exist_ok=True)
            for i in args.render:
                fp = os.path.join(out, f'slide_{i:02d}.png')
                pres.Slides(i).Export(fp, 'PNG', 1600, 900)
                print('렌더:', fp)
        return 1 if diffs and not args.apply else 0
    finally:
        if opened_here:
            pres.Close()


if __name__ == '__main__':
    sys.exit(main())
