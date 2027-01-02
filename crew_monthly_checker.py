# ==========================================
# crew_monthly_checker.py
# 버전: v3.23 (2027-01-02) — 규칙 파일에 오타가 있으면 점검을 중단하고 잘못된 곳을 표시, 편명을 하나도 읽지 못한 날짜는 이상없음 대신 조회 못 한 날짜로 표시,
#        엑셀 요약에 세이프티 명단 기준 월 표시, 엑셀 요약의 강조 색이 나오지 않던 문제 수정, 새 버전이 나와 있으면 실행하지 않고 안내
# 버전: v3.20 (2026-12-26) — 지정한 공항에 C등급 기장이 편조되면 참고로 표시 (CTS, 2027-03-28까지)
# 버전: v3.19 (2026-12-26) — 등급과 LV가 떨어져 표시돼도 저시정(LV) 표시가 빠지지 않게 수정, 부기장 칸에 훈련생이 먼저 표시돼도 유자격 부기장 기준으로 판정
# 버전: v3.18 (2026-12-26) — 4인 편성·중간 합류 편조의 세이프티 경고 누락과 잘못된 위반 표시 수정, 부기장 없음/무등급 단독 편조 확인 표시 추가,
#        조회하지 못한 날짜를 결과에 표시, 직전 조회와는 겹치는 날짜만 비교, 날짜마다 엑셀 저장
# 버전: v3.17 (2026-12-13) — X등급 기장·부기장이 해당 칸에 혼자 편조되면 확인 필요 경고 표시 (같은 칸에 유자격자가 있으면 훈련으로 보고 제외), 기장 칸에 유자격 기장과 X가 함께 있으면 유자격 기장 기준으로 판정
# 버전: v3.16 (2026-12-02) — 부기장 본인 기준 기장 등급 제한(foLimit side=fo) 지원
# 버전: v3.15 (2026-11-18) — 등급 강제를 한 사람에 기간별 여러 건 지정 가능(예: C → A 순차 적용)
# 버전: v3.14 (2026-11-18) — 기간 한정 부기장 등급 제한(foLimit) 지원
# 버전: v3.13 (2026-10-17) — 사내심사관(dlcp)/교관(flti) 명단 최신화, 노선심사관(cp)은 dlcp로 통합
# 버전: v3.12 (2026-10-15) — 조회월 세이프티 명단이 없으면 경고 표시 (이전 달 명단 대체 사용 시)
# 버전: v3.11 (2026-09-22) — 엑셀 결과 시트 가독성 추가 개선
# - v3.11: 긴 내용이 잘리지 않게 행높이 자동 계산 / 셀 테두리 추가 / 헤더 행 고정(freeze_panes)
# - v3.10: 규정위반/내부위반/참고 행 배경을 다크 톤 → 엑셀 표준 옅은 색(빨강/노랑/파랑) + 진한 글씨로 교체
# 버전: v3.9 (2026-09-22) — 엑셀 저장 위치를 못 찾는 문제("파일이 안 보인다") 개선
# - v3.9: 바탕화면 경로를 Windows 레지스트리에서 직접 조회(OneDrive 리디렉션 정확히 잡아냄)
#         + 저장 후 파일 자동으로 열어줌 (경로 찾아 헤맬 필요 없음)
# - v3.8: 등급 강제 오버라이드에 시작일(from) 지원 추가 (기존엔 종료일 until 만 가능)
# - v3.7: 실행 시 bs4/playwright/openpyxl 미설치를 자동 감지, pip 자동 설치 후 계속 진행
#         (신규 PC/계정에서 "ModuleNotFoundError: No module named 'bs4'" 같은 오류로
#          바로 멈추는 대신, 처음 1회만 자동으로 설치하고 넘어감)
# - v3.6: 기장셀 없는 행의 훈련생/동승자를 해당 레그에 병합(기존 FO 유지) → 세이프티 불가 FO 감지
# - v3.5: 기장훈련생(FO등급 무관 예외) 처리 추가
# - 파서 재작성: 부분합류 크루(기장셀 빈 행) 오인식 버그 수정
# - 레그 단위 정밀 판정: 실제 담당 구간의 인원만 위반 판정
# - 세이프티 명단 월별 자동 적용(SP_BY_MONTH), 조회일 기준 자동선택
# - 1000시간 요건(생지공항 NTG/DAT/NGB/HET) 추가
# - 국내선 판정 기준: 레그 하나라도 국내면 포함(기존 전체구간→변경)
# - 공항 최신화(NGB, HET), ALV/CLV 표기 제거(실사용 없음 확인됨)
# - 편조 테이블 자동탐색(tables[1] 폴백 유지)
# 기능: CMS 편조점검 월간 자동 조회 (규정위반/내부위반/참고 엑셀 저장)
# 문의: 승무계획팀
# ==========================================
import subprocess
import sys as _sys

def _ensure_pkg(import_name, pip_name=None):
    """PC/계정이 바뀌어 라이브러리가 없을 때 수동 설치 없이 자동으로 깔아준다."""
    try:
        __import__(import_name)
    except ImportError:
        print(f"[시스템] {pip_name or import_name} 라이브러리가 없어 자동으로 설치합니다... (최초 1회, 잠시 걸릴 수 있습니다)")
        subprocess.run([_sys.executable, "-m", "pip", "install", pip_name or import_name],
                        check=False, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)

for _imp, _pip in [("bs4", "beautifulsoup4"), ("playwright", "playwright"), ("openpyxl", "openpyxl")]:
    _ensure_pkg(_imp, _pip)

import asyncio
import re
import calendar
from datetime import datetime
from bs4 import BeautifulSoup
from playwright.async_api import async_playwright, TimeoutError as PWTimeout
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from tkinter import messagebox
import tkinter as tk
import os
import sys
import json
import time
import urllib.request

CMS_URL  = "https://crew.eastarjet.com/cms/Admin/Schedule/CrewPairs/CrewPairList.php"
HEADLESS = False
# 콘솔 배너(main() 상단)가 이 두 값을 그대로 출력한다.
# 버전을 올릴 때 파일 맨 위 changelog 주석뿐 아니라 여기도 같이 바꿔야
# 배너에 날짜가 안 밀린다 (v3.8 이전엔 배너 날짜가 하드코딩돼 있어 밀렸던 문제 수정).
VERSION = 'v3.23'
UPDATED = '2027-01-02'
# ==========================================
# 편조점검 규칙 로딩
# 규칙(공항등급/세이프티명단/1000시간명단/등급강제)은 GitHub의 rules.json
# 한 곳에서만 관리한다. crew_check.js(북마클릿)와 이 파일이 같은 파일을 읽으므로
# rules.json만 수정하면 양쪽에 동시 반영된다.
# ==========================================
RULES_URL = "https://raw.githubusercontent.com/vipywk-lab/Crew-checker/main/rules.json"

CODE_URL = "https://raw.githubusercontent.com/vipywk-lab/Crew-checker/main/crew_monthly_checker.py"

def stop_with(title, msg):
    """안내를 띄우고 프로그램을 중단한다."""
    print("\n" + msg)
    try:
        root = tk.Tk(); root.withdraw()
        messagebox.showerror(title, msg)
        root.destroy()
    except Exception:
        pass
    sys.exit(1)

def check_version():
    """GitHub에 더 높은 버전이 있으면 중단한다. (규칙은 최신인데 판정만 예전 방식으로 하는 것을 방지)"""
    try:
        req = urllib.request.Request(CODE_URL + "?_=" + str(int(time.time())), headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=15) as res:
            m = re.search(r"^VERSION\s*=\s*['\"]v(\d+(?:\.\d+)*)", res.read().decode("utf-8"), re.M)
        if not m:
            raise ValueError("버전 표시를 찾지 못함")
    except Exception as e:
        stop_with("버전 확인 실패", f"최신 버전인지 확인할 수 없어 점검을 중단합니다.\n\n사유: {e}\n\n"
                  f"네트워크 또는 GitHub 접속 상태를 확인한 뒤 다시 실행해주세요.")
    num = lambda v: tuple(int(x) for x in re.findall(r'\d+', v))
    if num(m.group(1)) > num(VERSION[1:]):
        stop_with("업데이트 필요", f"새 버전이 있어 점검을 중단합니다.\n\n현재 {VERSION}, 최신 v{m.group(1)}\n\n"
                  f"NAS의 최신 파일로 실행해주세요. NAS 파일도 예전 버전이면 승무계획팀 담당자에게 알려주세요.")

def rules_errors(R):
    """규칙 파일 형식 검사. 북마클릿 rulesErrors와 같은 규칙"""
    err = []
    name_re, ap_re = re.compile(r'[가-힣]{2,5}'), re.compile(r'[A-Z]{3,4}')
    txt = lambda v: '없음' if v is None else json.dumps(v, ensure_ascii=False)
    is_name = lambda v, e=None: isinstance(v, str) and bool(name_re.fullmatch(v))
    is_ap = lambda v: isinstance(v, str) and bool(ap_re.fullmatch(v))
    is_grade = lambda v, e=None: v in ('A', 'B', 'C')

    def check_filled(v, path):
        # 비어 있으면 안 되는 목록
        if isinstance(v, list) and not v:
            err.append(f'{path}: 목록이 비어 있음')

    def check_list(v, path, ok):
        if not isinstance(v, list):
            err.append(f'{path}: 목록이 없거나 형식이 다름')
            return
        err.extend(f'{path}: 잘못된 값 {txt(x)}' for x in v if not ok(x))

    def is_day(v):
        if not isinstance(v, str) or not re.fullmatch(r'[0-9]{4}-[0-9]{2}-[0-9]{2}', v):
            return False
        try:
            datetime.strptime(v, '%Y-%m-%d')
            return True
        except ValueError:
            return False

    def check_entry(e, path, spec):
        if not isinstance(e, dict):
            err.append(f'{path}: 형식이 다름')
            return
        err.extend(f'{path}: 알 수 없는 항목 {k}' for k in e if not k.startswith('_') and k not in ('from', 'until') and k not in spec)
        err.extend(f'{path}: {k} 값 확인 {txt(e.get(k))}' for k, ok in spec.items() if not ok(e.get(k), e))
        bad_day = [k for k in ('from', 'until') if k in e and not is_day(e[k])]
        err.extend(f'{path}: {k} 날짜 확인 {txt(e[k])}' for k in bad_day)
        if not bad_day and e.get('from') and e.get('until') and e['from'] > e['until']:
            err.append(f'{path}: 시작일이 종료일보다 늦음')

    if not isinstance(R, dict):
        return ['파일 형식이 다름']
    airports = R.get('airports') if isinstance(R.get('airports'), dict) else {}
    seen = {}
    for g in 'ABC':
        check_list(airports.get(g), f'airports.{g}', is_ap)
        check_filled(airports.get(g), f'airports.{g}')
        for x in airports.get(g) if isinstance(airports.get(g), list) else []:
            if seen.get(str(x), g) != g:
                err.append(f'airports: {x}가 {seen[str(x)]}와 {g}에 모두 있음')
            seen[str(x)] = g
    for k in ('koreanAirports', 'hr1000Airports', 'watchAirports'):
        check_list(R.get(k), k, is_ap)
    check_filled(R.get('koreanAirports'), 'koreanAirports')
    # 등급표에 없는 공항코드는 오타로 봄
    hr = R.get('hr1000Airports')
    err.extend(f'hr1000Airports: {x}가 공항 등급표에 없음' for x in (hr if isinstance(hr, list) else []) if is_ap(x) and x not in seen)
    for k in ('cxrBan', 'dadBan', 'foAonly', 'foABonly', 'qa', 'dlcp', 'flti', 'hr1000', 'captainTrainee'):
        check_list(R.get(k), k, is_name)
    months = R.get('safetyByMonth')
    if not isinstance(months, dict) or not any(not k.startswith('_') for k in months):
        err.append('safetyByMonth: 없음')
    else:
        for k, m in months.items():
            if k.startswith('_'):
                continue
            if not re.fullmatch(r'[0-9]{4}-(0[1-9]|1[0-2])', k):
                err.append(f'safetyByMonth: 잘못된 월 {k}')
            m = m if isinstance(m, dict) else {}
            check_list(m.get('ban'), f'safetyByMonth.{k}.ban', is_name)
            check_list(m.get('ok'), f'safetyByMonth.{k}.ok', is_name)
    if not isinstance(R.get('gradeOverride'), dict):
        err.append('gradeOverride: 없음')
    else:
        for n, v in R['gradeOverride'].items():
            if n.startswith('_'):
                continue
            if not is_name(n):
                err.append(f'gradeOverride: 잘못된 이름 {n}')
            es, path = v if isinstance(v, list) else [v], f'gradeOverride.{n}'
            check_filled(es, path)
            for e in es:
                check_entry(e, path, {'grade': is_grade})
            # 기간이 겹치면 앞 항목만 적용되므로 오류로 봄
            if all(isinstance(e, dict) and all(k not in e or is_day(e[k]) for k in ('from', 'until')) for e in es):
                for i, a in enumerate(es):
                    for b in es[i + 1:]:
                        if a.get('from', '0') <= b.get('until', '9') and b.get('from', '0') <= a.get('until', '9'):
                            err.append(f'{path}: 기간이 겹침')
    for key, spec in (('foLimit', {'name': is_name, 'rule': lambda v, e: v == 'AB' or ('rule' not in e if e.get('side') == 'fo' else v == 'A'),
                                   'side': lambda v, e: v in (None, 'fo')}),
                      ('capNotice', {'airport': lambda v, e: isinstance(v, str) and v in seen, 'grade': is_grade})):
        if not isinstance(R.get(key), list):
            err.append(f'{key}: 목록이 없거나 형식이 다름')
        else:
            for i, e in enumerate(R[key]):
                check_entry(e, f'{key} {i + 1}번째', spec)
    return err

def load_rules():
    """GitHub에서 규칙 파일을 읽어온다. 실패 시 프로그램을 중단한다.
    (오래된 규칙으로 잘못 판정하는 것보다 실행하지 않는 편이 안전)"""
    try:
        req = urllib.request.Request(
            RULES_URL + "?_=" + str(int(time.time())),
            headers={"User-Agent": "Mozilla/5.0"}
        )
        with urllib.request.urlopen(req, timeout=15) as res:
            return json.loads(res.read().decode("utf-8"))
    except Exception as e:
        msg = (f"규칙 파일(rules.json)을 불러올 수 없어 점검을 중단합니다.\n\n"
               f"사유: {e}\n\n"
               f"네트워크 또는 GitHub 접속 상태를 확인한 뒤 다시 실행해주세요.")
        print("\n" + msg)
        try:
            root = tk.Tk(); root.withdraw()
            messagebox.showerror("규칙 파일 로드 실패", msg)
            root.destroy()
        except Exception:
            pass
        sys.exit(1)

check_version()
RULES = load_rules()
_bad = rules_errors(RULES)
if _bad:
    # 오타가 있으면 일부 규칙이 빠진 채 판정되므로 중단
    stop_with("규칙 파일 오류", "규칙 파일(rules.json)에 잘못된 내용이 있어 점검을 중단합니다.\n\n" + "\n".join(_bad[:8])
              + (f"\n외 {len(_bad) - 8}건" if len(_bad) > 8 else "") + "\n\n승무계획팀 담당자에게 알려주세요.")

CFG = {
    "A": set(RULES["airports"]["A"]),
    "B": set(RULES["airports"]["B"]),
    "C": set(RULES["airports"]["C"]),
    "cxrBan" : set(RULES["cxrBan"]),
    "dadBan" : set(RULES["dadBan"]),
    "foAonly": set(RULES["foAonly"]),
    "foABonly": set(RULES["foABonly"]),
    "foLimit": RULES.get("foLimit", []),
    "qa"     : set(RULES["qa"]),
    "dlcp"   : set(RULES.get("dlcp", RULES.get("cp", []))),
    "flti"   : set(RULES.get("flti", [])),
    "gradeOverride": RULES.get("gradeOverride", {}),
    "hr1000Airports": set(RULES["hr1000Airports"]),
    "hr1000": set(RULES["hr1000"]),
    "captainTrainee": set(RULES.get("captainTrainee", [])),
    "capNotice": RULES.get("capNotice", []),
}

# 월별 세이프티(FO) 불가/예외 명단 (rules.json 에서 로딩)
SP_BY_MONTH = {
    ym: {"ban": set(v["ban"]), "ok": set(v["ok"])}
    for ym, v in RULES["safetyByMonth"].items() if not ym.startswith("_")
}

def get_sp_lists(ym):
    """조회월(YYYY-MM) 기준 SP 명단 선택. 없으면 가장 가까운 이전월, 그마저 없으면 가장 이른월."""
    keys = sorted(SP_BY_MONTH.keys())
    if ym in SP_BY_MONTH:
        key = ym
    else:
        earlier = [k for k in keys if k <= ym]
        key = earlier[-1] if earlier else keys[0]
    return SP_BY_MONTH[key]["ban"], SP_BY_MONTH[key]["ok"], key

NAME_RE  = re.compile(r'[가-힣]{2,5}(?:[ABCX](?:LV)?)?')
GRADE_RE = re.compile(r'^[가-힣]{2,5}([ABCX])(?:LV)?')
LV_RE    = re.compile(r'^[가-힣]{2,5}[ABCX](LV)$')

def get_name(s):
    return re.sub(r'[ABCX](?:LV)?.*$', '', s)

def get_site_grade(s):
    m = GRADE_RE.match(s)
    return m.group(1) if m else ''

# main()이 날짜를 순회하며 갱신하는 "현재 조회 중인 스케줄 날짜"(YYYY-MM-DD).
# gradeOverride의 만료(until) 판정 기준으로 사용됨.
_current_schedule_date = None

def ov_active(ov, d):
    return (not ov.get('from') or d >= ov['from']) and (not ov.get('until') or d <= ov['until'])

def fo_limit_on(name, rule):
    sd = _current_schedule_date or datetime.now().strftime('%Y-%m-%d')
    return any(e.get('name') == name and e.get('rule') == rule and e.get('side') != 'fo' and ov_active(e, sd) for e in CFG["foLimit"])

def cap_limit_on(fo_name):
    sd = _current_schedule_date or datetime.now().strftime('%Y-%m-%d')
    return any(e.get('name') == fo_name and e.get('side') == 'fo' and ov_active(e, sd) for e in CFG["foLimit"])

def ov_for(n, sd):
    # 한 사람에 기간별 여러 건 지정 가능: 값이 dict 1개 또는 list. 해당 날짜에 유효한 것을 반환
    v = CFG["gradeOverride"].get(n)
    if not v:
        return None
    for ov in (v if isinstance(v, list) else [v]):
        if ov_active(ov, sd):
            return ov
    return None

def get_grade(s):
    n = get_name(s)
    sd = _current_schedule_date or datetime.now().strftime('%Y-%m-%d')
    ov = ov_for(n, sd)
    if ov:
        return ov["grade"]
    return get_site_grade(s)

def is_graded(n):
    return get_grade(n) in ('A', 'B', 'C')

def get_lv(s):
    m = LV_RE.match(s)
    return m.group(1) if m else ''

def is_junk(s):
    return bool(re.match(r'^\d{1,2}/\d{1,2}', s)) or '편조' in s or '점검' in s or len(s) == 0

# 국내선 판별: 레그 하나라도 국내면 국내선으로 간주 (crew_check.js v19 이후 기준)
KR = set(RULES["koreanAirports"])
WATCH = set(RULES.get("watchAirports", []))
def is_dom(rt):
    p = str(rt or '').split('/')
    return len(p) > 1 and p[0] in KR and p[1] in KR

def hits_watch(rt):
    p = str(rt or '').split('/')
    return len(p) > 1 and (p[0] in WATCH or p[1] in WATCH)

def is_dom_tab(rt):
    """국내선 탭 포함 여부. 순수 국내이거나, 관심공항(제주 등)을 오가면
    국제선이어도 포함한다 (기상 악화 시 해당 공항 관련 전 편 확인용)."""
    return is_dom(rt) or hits_watch(rt)

def pick_table(tables):
    """편조 테이블 자동 탐색: 노선 패턴(XXX/XXX)이 가장 많은 테이블 선택.
    CMS 구조가 바뀌어 못 찾으면 기존 방식(tables[1])으로 폴백."""
    best, best_score = None, 0
    route_re = re.compile(r'[A-Z]{3,4}/[A-Z]{3,4}')
    for t in tables:
        txt = t.get_text(' ', strip=True)
        score = len(route_re.findall(txt))
        if score > best_score:
            best_score, best = score, t
    if best_score >= 3:
        return best
    return tables[1] if len(tables) > 1 else None

def parse_table(html):
    """행(tr) 단위로 셀 파싱. 기장셀(cells[0]) 유무를 hasCap 으로 보존."""
    soup = BeautifulSoup(html, 'html.parser')
    tables = soup.find_all('table')
    tb = pick_table(tables)
    if tb is None:
        return []
    rows = []
    for tr in tb.find_all('tr'):
        cells = tr.find_all('td')
        if not cells or len(cells) < 3:
            t = tr.get_text(' ', strip=True)
            if t:
                rows.append({'line': t, 'hasCap': True})
            continue

        def cell_txt(c):
            txt = re.sub(r'\s+', ' ', c.get_text(' ', strip=True))
            # CMS HTML: 이름·등급·LV 사이 공백 제거 ("홍길동 C LV" → "홍길동CLV"). 북마클릿 cellTxt와 같은 규칙
            txt = re.sub(r'([가-힣]) *([ABCX]) *(LV)?(?![A-Za-z])', lambda m: m[1] + m[2] + (m[3] or ''), txt)
            return txt

        cap_cell   = cell_txt(cells[0])
        fo_cell    = cell_txt(cells[1])
        extra_cell = cell_txt(cells[2]) if len(cells) > 2 else ''

        caps   = NAME_RE.findall(cap_cell)
        fos    = NAME_RE.findall(fo_cell)
        extras = NAME_RE.findall(extra_cell)

        # 기장 칸에 여러 명이면 유자격(A/B/C) 기장을 앞으로 (X 훈련생이 먼저 표시돼도 실제 기장 기준으로 판정, 강제 등급 반영)
        caps = sorted(caps, key=lambda n: 0 if is_graded(n) else 1)
        # 부기장 칸도 유자격 부기장을 앞으로 (훈련생이 먼저 표시돼도 실제 부기장 기준으로 판정)
        fos = sorted(fos, key=lambda n: 0 if is_graded(n) else 1)
        rest = ' '.join(cell_txt(cells[i]) for i in range(3, len(cells)))

        ordered = []
        for k in range(max(len(caps), len(fos))):
            if k < len(caps): ordered.append(caps[k])
            if k < len(fos):  ordered.append(fos[k])
        ordered += extras

        line = (' '.join(ordered) + ' ' + rest).strip()
        if line:
            rows.append({'line': line, 'hasCap': len(caps) > 0, 'nFo': len(fos), 'capCell': caps, 'foCell': fos})
    return rows

TOKEN_RE = re.compile(
    r'(\d{2}:\d{2})'
    r'|([A-Z]{3,4}/[A-Z]{3,4})'
    r'|(\d{3,4}F?)(?![\d:])'
    r'|([가-힣]{2,5}(?:[ABCX](?:LV)?)?)'
)

def make_legs(flights, fo, extra, fo_seat=None):
    # foSeat: 그 레그의 부기장 칸에 있는 사람 (칸 구조를 모르면 None)
    return [{'fl': f['fl'], 'rt': f['rt'], 'fo': fo or '', 'extra': list(extra or []),
             'foSeat': list(fo_seat) if fo_seat is not None else None} for f in flights]

def fo_eff_of(s):
    g = get_grade(s)
    if get_name(s) in CFG['captainTrainee'] or g == 'X':
        return 'SKIP'
    return g

def pair_bad(cap, fo):
    """짝에 따라 달라지는 위반이 있는지 (등급 조합, 개인별 편조 제한)"""
    cg, fe, cn = get_grade(cap), fo_eff_of(fo), get_name(cap)
    return ((cg == 'C' and fe != 'A') or (fe == 'C' and cg != 'A')
            or ((cn in CFG['foAonly'] or fo_limit_on(cn, 'A')) and fe != 'A')
            or ((cn in CFG['foABonly'] or fo_limit_on(cn, 'AB')) and fe not in ('A', 'B'))
            or (cg == 'C' and cap_limit_on(get_name(fo))))

def has_clean_pairing(caps, fos):
    """짝을 바꾸면 모든 조가 정상이 되는 조합이 있는지"""
    if not caps:
        return True
    return any(not pair_bad(caps[0], f) and has_clean_pairing(caps[1:], fos[:i] + fos[i + 1:])
               for i, f in enumerate(fos))

def parse_blocks(row_objs):
    """행(row) 단위로 block 생성. 기장셀 없는 행은 편명 겹치는 편조에 레그 단위로 정확히 병합."""
    # LV 단독 라인은 앞 행 마지막 이름에 병합
    merged = []
    for o in row_objs:
        L = o['line']
        if re.match(r'^LV$', L) and merged and re.search(r'[가-힣]{2,5}[ABCX]?$', merged[-1]['line']):
            merged[-1]['line'] += L
        else:
            merged.append({'line': L, 'hasCap': o['hasCap'], 'nFo': o.get('nFo'), 'capCell': o.get('capCell'), 'foCell': o.get('foCell')})
    clean = [o for o in merged if not is_junk(o['line'])]

    # 각 행(line)을 하나의 block으로 파싱 (line=block 1:1), hasCap 보존
    blocks = []
    for o in clean:
        typed = []
        for m in TOKEN_RE.finditer(o['line']):
            if m.group(1): typed.append(('time', m.group(1)))
            elif m.group(2): typed.append(('route', m.group(2)))
            elif m.group(3): typed.append(('flight', m.group(3)))
            elif m.group(4): typed.append(('name', m.group(4)))
        names, flights, i, N = [], [], 0, len(typed)
        while i < N and typed[i][0] == 'name':
            names.append(typed[i][1]); i += 1
        while i < N:
            if typed[i][0] == 'flight':
                f = typed[i][1]; i += 1
                if i < N and typed[i][0] == 'route':
                    r = typed[i][1]; i += 1
                    while i < N and typed[i][0] == 'time': i += 1
                    flights.append({'fl': f, 'rt': r})
            else:
                i += 1
        if names or flights:
            blocks.append({'names': names, 'flights': flights, 'hasCap': o['hasCap'], 'nFo': o.get('nFo'), 'capCell': o.get('capCell'), 'foCell': o.get('foCell')})

    # 편명만 있고 이름 없는 block은 앞 block에 편명 흡수 (연속 편명 대응)
    blk2 = []
    for b in blocks:
        if not b['names'] and b['flights'] and blk2:
            blk2[-1]['flights'].extend(b['flights'])
        elif b['names']:
            blk2.append(b)

    # 분류: 기장셀 있는 행 → main / 기장셀 없는 행 → pending(부분합류 후보)
    mains, pending, solos = [], [], []
    for b in blk2:
        if b['hasCap']:
            fo = b['names'][1] if len(b['names']) > 1 else ''
            extra = b['names'][2:]
            mains.append({'cap': b['names'][0], 'fo': fo, 'extra': extra,
                           'flights': b['flights'], 'legs': make_legs(b['flights'], fo, extra, b.get('foCell')),
                           'capCell': b.get('capCell'), 'foCell': b.get('foCell'), 'row': b['names']})
        else:
            pending.append(b)

    # 부분합류 병합: 기장 없는 행을 편명 겹치는 편조에 레그 단위로 정확히 붙임
    def is_sub(n):
        return get_grade(n) in ('X', '')

    for p in pending:
        # FO셀/기타셀 구분: nFo 없으면(구조 미상) 기존처럼 첫 이름=FO
        n_fo = p['nFo'] if isinstance(p.get('nFo'), int) else 1
        p_fos, p_extras = p['names'][:n_fo], p['names'][n_fo:]
        left, merged_any = {f['fl'] for f in p['flights']}, False
        # 등급 있는 FO셀 인원 → 해당 레그 FO 교대 / 훈련생·DH(무등급·X)와 기타셀 인원 → 기존 FO 유지하고 동승자로 추가
        fo_real = [n for n in p_fos if not is_sub(n)]
        fo_sub = [n for n in p_fos if is_sub(n)]
        # 가장 많이 겹치는 편조부터 붙이고, 남은 레그는 다음 편조에 붙임 (중간에 기장이 바뀌는 경우)
        while left:
            target, best = None, 0
            for m in mains:
                cnt = len(left & {f['fl'] for f in m['flights']})
                if cnt > best:
                    best, target = cnt, m
            if target is None:
                break
            merged_any = True
            hit = set()
            for leg in target['legs']:
                if leg['fl'] not in left:
                    continue
                hit.add(leg['fl'])
                add = fo_sub + p_extras
                if fo_real:
                    # 기장과 부기장이 1명씩인 편조에서 교대되는 원래 부기장만 빠지고, 이미 타고 있던 사람은 유지
                    t_fo, t_cap = target.get('foCell') or [], target.get('capCell') or []
                    swapped = (leg['fo'] in t_fo and not is_sub(leg['fo'])
                               and sum(map(is_graded, t_fo)) == 1 and sum(map(is_graded, t_cap)) <= 1)
                    keep = [leg['fo']] if leg['fo'] and not swapped else []
                    leg['extra'] = keep + leg['extra'] + fo_real[1:] + add
                    leg['fo'] = fo_real[0]
                else:
                    # 부기장 자리가 비어 있고 X가 부기장 칸에 있으면 그 레그의 부기장으로 봄
                    if not leg['fo']:
                        fx = next((i for i, n in enumerate(fo_sub) if get_grade(n) == 'X'), None)
                        if fx is not None:
                            leg['fo'] = add.pop(fx)
                    leg['extra'] = leg['extra'] + add
                if leg['foSeat'] is not None:
                    leg['foSeat'] = leg['foSeat'] + p_fos
            left -= hit
            # 대표 표시값(엑셀 상단 cap/fo 요약용)
            for nm in p['names']:
                if not target['fo']:
                    target['fo'] = nm
                elif nm != target['fo'] and nm not in target['extra']:
                    target['extra'].append(nm)
        if merged_any:
            continue
        if not all(is_sub(n) for n in p['names']) and len(p['names']) >= 2:
            fo = p['names'][1]
            extra = p['names'][2:]
            mains.append({'cap': p['names'][0], 'fo': fo, 'extra': extra,
                           'flights': p['flights'], 'legs': make_legs(p['flights'], fo, extra)})
        else:
            p['asSolo'] = True   # 겹치는 편조 없음 → 별도 표시
            solos.append(p)

    # 4인편성 split: 기장 칸에 유자격자가 2명 이상이고 짝이 될 부기장도 2명 이상일 때만 나눔
    result = []
    for m in mains:
        cap_cell, fo_cell, row_names = m.get('capCell') or [], m.get('foCell') or [], m.get('row') or []
        cap_gr = [n for n in cap_cell if is_graded(n)]
        others = [n for n in row_names if n not in cap_cell and n not in fo_cell]
        fo_gr = [n for n in fo_cell + others if is_graded(n)]
        n_pair = min(len(cap_gr), len(fo_gr))
        if n_pair < 2:
            result.append(m)
            continue
        cap_gr, fo_gr = cap_gr[:n_pair], fo_gr[:n_pair]
        # 짝에 들어가지 않은 사람은 어느 조인지 알 수 없으므로 모든 조의 동승자로 봄
        rest = [n for n in row_names if n not in cap_gr and n not in fo_gr]
        alt = has_clean_pairing(cap_gr, fo_gr)
        for c, f in zip(cap_gr, fo_gr):
            # 일부 레그만 합류한 사람은 그 레그에만 추가
            legs = [{'fl': leg['fl'], 'rt': leg['rt'], 'fo': f, 'foSeat': None,
                     'extra': rest + [n for n in [leg['fo']] + leg['extra'] if n and n not in row_names]}
                    for leg in m['legs']]
            result.append({'cap': c, 'fo': f, 'extra': list(rest), 'flights': m['flights'],
                            'legs': legs, 'pairAlt': alt and pair_bad(c, f)})

    for s in solos:
        if s.get('asSolo'):
            result.append({'isSolo': True, 'names': s['names'], 'flights': s['flights']})
    return result

def group_legs(legs):
    """fo/extra 조합이 같은 연속 레그를 하나의 그룹으로 묶음 (실제 담당 구간 기준)."""
    groups = []
    for leg in (legs or []):
        key = leg['fo'] + '|' + ','.join(leg['extra'])
        if groups and groups[-1]['key'] == key:
            groups[-1]['flights'].append({'fl': leg['fl'], 'rt': leg['rt']})
        else:
            groups.append({'key': key, 'fo': leg['fo'], 'extra': leg['extra'],
                            'flights': [{'fl': leg['fl'], 'rt': leg['rt']}]})
    return groups

def fo_seat_issue(b, leg, cap_g):
    """부기장 자리에 유자격자가 없는 레그의 경고 문구와 대상. 문제없으면 ('', '')"""
    seat = leg.get('foSeat')
    if seat is None or any(is_graded(n) for n in seat) or (leg['fo'] and is_graded(leg['fo'])):
        return '', ''
    # C기장 관숙 편성(FO A 동승)은 정상 편성이므로 제외
    if cap_g == 'C' and any(get_grade(n) == 'A' for n in leg['extra']):
        return '', ''
    x = next((n for n in seat if get_grade(n) == 'X'), None)
    if x:
        return 'X등급 부기장 단독 편조 (자격 미반영 의심, 확인 필요)', x
    if seat:
        return '무등급 부기장 단독 편조 (확인 필요)', seat[0]
    # 기장 칸에 2명 이상이면 캡틴 훈련 등으로 보고 제외
    if len(b.get('capCell') or []) >= 2:
        return '', ''
    return '부기장 없음 (확인 필요)', '-'

def check(blocks, sp_ban, sp_ok):
    violations, internalV = [], []
    seen = {'cc': set(), 'cf': set(), 'aa': set()}
    fl_set = set()
    ferry_set = set()

    for b in blocks:
        if b.get('isSolo'):
            fl_set.update(f['fl'] for f in b['flights'])
            ferry_set.update(f['fl'] for f in b['flights'] if f['fl'].endswith('F'))
            fls0 = '/'.join(f['fl'] for f in b['flights'])
            dom0 = bool(b['flights']) and any(is_dom_tab(f['rt']) for f in b['flights'])
            for n in b.get('names', []):
                g = get_grade(n)
                label = 'DH/훈련' if g == 'X' else '추가탑승'
                internalV.append({'type': '참고', 'note': True, 'detail': label,
                                   'fl': fls0, 'pair': get_name(n), 'dom': dom0})
            continue

        cap_n, cap_g = get_name(b['cap']), get_grade(b['cap'])
        fo_disp = get_name(b['fo']) if b['fo'] else ''
        fls = '/'.join(f['fl'] for f in b['flights'])
        fl_set.update(f['fl'] for f in b['flights'])
        ferry_set.update(f['fl'] for f in b['flights'] if f['fl'].endswith('F'))
        cur_dom = bool(b['flights']) and any(is_dom_tab(f['rt']) for f in b['flights'])

        # 사람 속성(사이트등급 갱신/LV/심사관)은 편조 대표 인원 기준 1회만 표시
        for raw in [b['cap'], b['fo']] + list(b.get('extra', [])):
            if not raw:
                continue
            nm, sg = get_name(raw), get_site_grade(raw)
            sd0 = _current_schedule_date or datetime.now().strftime('%Y-%m-%d')
            ov0 = ov_for(nm, sd0)
            if ov0 and sg == ov0['grade']:
                    internalV.append({'type': '참고', 'note': True,
                                       'detail': '✅사이트 등급 갱신 확인(오버라이드 해제 가능)',
                                       'fl': fls, 'pair': f"{nm}({sg})", 'dom': cur_dom})
            lv = get_lv(raw)
            if lv:
                internalV.append({'type': '참고', 'note': True, 'detail': '🌫️LV 저시정 제한',
                                   'fl': fls, 'pair': f"{get_name(raw)} ({get_grade(raw)}{lv})", 'dom': cur_dom})
        # 기장 칸에 유자격자가 없음 → 자격 미반영 의심. 같은 칸에 유자격자가 있으면 훈련으로 보고 제외
        cap_cell = b.get('capCell') or []
        if cap_cell and not any(is_graded(n) for n in cap_cell):
            solo = None
            if any(get_grade(n) == 'X' for n in cap_cell):
                solo = 'X등급 기장 단독 편조 (자격 미반영 의심, 확인 필요)'
            elif b['flights']:
                solo = '무등급 기장 단독 편조 (확인 필요)'
            if solo:
                internalV.append({'type':'내부위반','detail':solo,'fl':fls,'pair':f"{b['cap']}/{b['fo'] or '-'}",
                                   'ap':'','dom':cur_dom})
        # 부기장 자리는 레그별로 확인 (일부 레그만 합류한 사람 포함)
        seat_runs = []
        for leg in b.get('legs') or []:
            h, who = fo_seat_issue(b, leg, cap_g)
            if seat_runs and seat_runs[-1][:2] == (h, who):
                seat_runs[-1][2].append(leg)
            else:
                seat_runs.append((h, who, [leg]))
        for h, who, run_legs in seat_runs:
            if h:
                internalV.append({'type':'내부위반','detail':h,'fl':'/'.join(x['fl'] for x in run_legs),
                                   'pair':f"{b['cap']}/{who}",'ap':'','dom':any(is_dom_tab(x['rt']) for x in run_legs)})
        # 지정한 공항에 지정한 등급의 기장이 편조되면 알림 (위반 아님, 기간은 rules.json capNotice)
        for e in CFG['capNotice']:
            if not ov_active(e, _current_schedule_date or datetime.now().strftime('%Y-%m-%d')):
                continue
            nf = [f for f in b['flights'] if e['airport'] in str(f['rt'] or '').split('/')]
            if not nf:
                continue
            until = f", {e['until']}까지" if e.get('until') else ''
            for n in cap_cell or [b['cap']]:
                if get_grade(n) == e['grade']:
                    internalV.append({'type':'참고','note':True,'detail':f"⚠️{e['airport']} {e['grade']}등급 기장 편조 (확인 필요{until})",
                                       'fl':'/'.join(f['fl'] for f in nf),'pair':f"{get_name(n)}({e['grade']})",'dom':cur_dom})
        if cap_n in CFG['qa']:
            internalV.append({'type':'참고','note':True,'detail':'ℹ️품질심사관','fl':fls,'pair':cap_n,'dom':cur_dom})
        if fo_disp and get_name(b['fo']) in CFG['qa']:
            internalV.append({'type':'참고','note':True,'detail':'ℹ️품질심사관','fl':fls,'pair':get_name(b['fo']),'dom':cur_dom})
        if cap_n in CFG['dlcp']:
            internalV.append({'type':'참고','note':True,'detail':'ℹ️사내심사관','fl':fls,'pair':cap_n,'dom':cur_dom})
        if fo_disp and get_name(b['fo']) in CFG['dlcp']:
            internalV.append({'type':'참고','note':True,'detail':'ℹ️사내심사관','fl':fls,'pair':get_name(b['fo']),'dom':cur_dom})
        if cap_n in CFG['flti']:
            internalV.append({'type':'참고','note':True,'detail':'ℹ️교관','fl':fls,'pair':cap_n,'dom':cur_dom})
        if fo_disp and get_name(b['fo']) in CFG['flti']:
            internalV.append({'type':'참고','note':True,'detail':'ℹ️교관','fl':fls,'pair':get_name(b['fo']),'dom':cur_dom})

        # ── 규정/세이프티 판정은 실제 담당 구간(레그 그룹) 단위로 정확히 처리 ──
        src_legs = b.get('legs') or [{'fl': f['fl'], 'rt': f['rt'], 'fo': b['fo'], 'extra': b.get('extra', [])} for f in b['flights']]
        groups = group_legs(src_legs)

        for grp in groups:
            grp_fo = grp['fo'] or ''
            grp_extra = grp['extra'] or []
            grp_fo_n, grp_fo_g = get_name(grp_fo), get_grade(grp_fo)
            is_capt_trainee = bool(grp_fo) and grp_fo_n in CFG['captainTrainee']
            grp_fo_eff = 'SKIP' if grp_fo_g == 'X' else (grp_fo_g if grp_fo_g else '')
            if is_capt_trainee:
                grp_fo_eff = 'SKIP'
            grp_fls = '/'.join(f['fl'] for f in grp['flights'])
            pair = f"{b['cap']}/{grp_fo or '-'}"
            alt_msg = ' - 4인 편성, 짝 확인 필요' if b.get('pairAlt') else ''
            # FO 없이 기장 칸의 X와 둘만 타는 캡틴 훈련이면 부기장 등급 제한을 적용하지 않음
            is_cap_training = grp_fo_g == 'X' and grp_fo in (b.get('capCell') or [])
            grp_dom = any(is_dom_tab(f['rt']) for f in grp['flights'])
            if is_capt_trainee:
                internalV.append({'type':'참고','note':True,'detail':'✈️기장훈련생(등급체크 제외)',
                                   'fl':grp_fls,'pair':f"{grp_fo_n}({grp_fo_g})",'dom':grp_dom})

            # 세이프티
            has_trainee = (cap_g in ('', 'X')) or (grp_fo_g in ('', 'X')) or any(get_grade(e) in ('', 'X') for e in grp_extra)
            if has_trainee:
                for rw in [b['cap'], grp_fo] + list(grp_extra):
                    if not rw:
                        continue
                    nm, g = get_name(rw), get_grade(rw)
                    if g in ('', 'X'):
                        continue
                    if nm not in sp_ban:
                        continue
                    if nm in sp_ok:
                        internalV.append({'type':'참고','note':True,'detail':'ℹ️SP 예외자(세이프티 가능)',
                                           'fl':grp_fls,'pair':f"{nm} - 훈련/관숙 동승, 세이프티 가능",'dom':grp_dom})
                    else:
                        internalV.append({'type':'내부위반','detail':'세이프티 불가자 + 훈련/관숙 동승 (확인 필요)',
                                           'fl':grp_fls,'pair':f"{nm} / {pair}",'dom':grp_dom})

            for flt in grp['flights']:
                org, dst = (flt['rt'].split('/') if '/' in flt['rt'] else (flt['rt'], ''))

                if cap_g == 'C':
                    ok = grp_fo_eff == 'A'
                    obs = None
                    if not ok and grp_fo_eff in ('SKIP', ''):
                        obs = next((e for e in grp_extra if get_grade(e) == 'A'), None)
                        if obs: ok = True
                    ck = f"cc|{pair}"
                    if ck not in seen['cc']:
                        seen['cc'].add(ck)
                    if not ok:
                        msg = 'C기장 관숙 편성 위반(FO A 동승 필요)' if grp_fo_eff in ('SKIP', '') else 'C기장 페어링 위반'
                        violations.append({'type':'규정위반','detail':msg + alt_msg,'fl':flt['fl'],'pair':pair,'ap':'','dom':grp_dom})
                    for ap in (org, dst):
                        if ap in CFG['B']:
                            violations.append({'type':'규정위반','detail':'B공항 C기장 위반','fl':flt['fl'],'pair':pair,'ap':ap,'dom':grp_dom})
                        if ap and ap not in CFG['A'] and ap not in CFG['B'] and ap not in CFG['C']:
                            violations.append({'type':'규정위반','detail':'C기장 분류외 공항 위반','fl':flt['fl'],'pair':pair,'ap':ap,'dom':grp_dom})

                if grp_fo_eff == 'C':
                    ok2 = cap_g == 'A'
                    if not ok2:
                        violations.append({'type':'규정위반','detail':'C부기장 페어링 위반' + alt_msg,'fl':flt['fl'],'pair':pair,'ap':'','dom':grp_dom})
                    for ap in (org, dst):
                        if ap and ap not in CFG['A'] and ap not in CFG['B'] and ap not in CFG['C']:
                            violations.append({'type':'규정위반','detail':'C부기장 분류외 공항 위반','fl':flt['fl'],'pair':pair,'ap':ap,'dom':grp_dom})

                for ap in (org, dst):
                    if ap in CFG['A']:
                        cok = cap_g == 'A'
                        fok = grp_fo_eff in ('A', 'SKIP')
                        if not cok:
                            violations.append({'type':'규정위반','detail':'A공항 기장 등급 위반','fl':flt['fl'],'pair':pair,'ap':ap,'dom':grp_dom})
                        if not fok:
                            violations.append({'type':'규정위반','detail':'A공항 부기장 등급 위반','fl':flt['fl'],'pair':pair,'ap':ap,'dom':grp_dom})
                    if ap and cap_g != 'C' and ap not in CFG['A'] and ap not in CFG['B'] and ap not in CFG['C']:
                        internalV.append({'type':'참고','note':True,'detail':'ℹ️분류외 공항 운항 (공항 등급표 확인 필요)',
                                           'fl':grp_fls,'pair':f"{b['cap']} ({ap})",'dom':grp_dom})
                    if ap == 'CXR' and cap_n in CFG['cxrBan']:
                        internalV.append({'type':'내부위반','detail':'CXR 금지','fl':flt['fl'],'pair':b['cap'],'ap':'','dom':grp_dom})
                    if ap == 'DAD' and cap_n in CFG['dadBan']:
                        internalV.append({'type':'내부위반','detail':'DAD 금지','fl':flt['fl'],'pair':b['cap'],'ap':'','dom':grp_dom})
                    if ap in CFG['hr1000Airports']:
                        if cap_n not in CFG['hr1000']:
                            violations.append({'type':'규정위반','detail':'1000시간 미만 기장 운항 (생지공항 전용요건)',
                                                'fl':flt['fl'],'pair':b['cap'],'ap':ap,'dom':grp_dom})
                        else:
                            internalV.append({'type':'참고','note':True,'detail':'🛫생지공항(1000hr↑) 정상',
                                               'fl':grp_fls,'pair':f"{b['cap']} ({ap})",'dom':grp_dom})

                if not is_cap_training and (cap_n in CFG['foAonly'] or fo_limit_on(cap_n, 'A')):
                    if grp_fo_eff != 'A':
                        internalV.append({'type':'내부위반','detail':f'{cap_n} FO제한위반{alt_msg}','fl':flt['fl'],'pair':grp_fo,'ap':'','dom':grp_dom})
                if grp_fo_n and cap_g == 'C' and cap_limit_on(grp_fo_n):
                    internalV.append({'type':'내부위반','detail':f'{grp_fo_n} 기장제한위반(B 이상 기장과 편조){alt_msg}','fl':flt['fl'],'pair':b['cap'],'ap':'','dom':grp_dom})
                if not is_cap_training and (cap_n in CFG['foABonly'] or fo_limit_on(cap_n, 'AB')):
                    if grp_fo_eff not in ('A', 'B'):
                        internalV.append({'type':'내부위반','detail':f'{cap_n} FO제한위반{alt_msg}','fl':flt['fl'],'pair':grp_fo,'ap':'','dom':grp_dom})

            if grp_fo_g == 'X':
                internalV.append({'type':'참고','note':True,'detail':'DH/훈련','fl':grp_fls,'pair':grp_fo_n,'dom':grp_dom})
            if grp_extra:
                ng = [e for e in grp_extra if get_grade(e) == '' and re.match(r'^[가-힣]{2,4}$', e)]
                g2 = [e for e in grp_extra if get_grade(e) in ('A', 'B', 'C')]
                gx = [e for e in grp_extra if get_grade(e) == 'X']
                if ng:
                    internalV.append({'type':'참고','note':True,'detail':'추가탑승','fl':grp_fls,'pair':','.join(ng),'dom':grp_dom})
                if g2:
                    internalV.append({'type':'참고','note':True,'detail':'추가탑승','fl':grp_fls,'pair':','.join(g2),'dom':grp_dom})
                if gx:
                    internalV.append({'type':'참고','note':True,'detail':'DH/훈련','fl':grp_fls,
                                       'pair':','.join(get_name(e) for e in gx),'dom':grp_dom})

    # 같은 참고 표시는 한 번만 남김 (4인 편성에서 동승자가 두 조에 모두 붙는 경우 등)
    seen_note, uniq = set(), []
    for v in internalV:
        if v.get('note'):
            k = (v['detail'], v['fl'], v['pair'])
            if k in seen_note:
                continue
            seen_note.add(k)
        uniq.append(v)
    return violations, uniq, len(fl_set), len(ferry_set)

def _registry_desktop_path():
    """Windows 레지스트리에 기록된 실제 바탕화면 경로를 읽는다.
    OneDrive로 바탕화면이 리디렉션된 경우 env 변수(OneDrive 등)로는 못 잡아내는
    케이스가 있어("엑셀 파일이 안 보인다" 원인) 가장 신뢰도 높은 방법인 레지스트리를
    최우선으로 시도한다."""
    try:
        import winreg
        key = winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r'Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders'
        )
        path, _ = winreg.QueryValueEx(key, 'Desktop')
        path = os.path.expandvars(path)
        if os.path.isdir(path):
            return path
    except Exception:
        pass
    return None

def get_desktop_path():
    """실제 바탕화면 폴더를 찾는다. OneDrive로 바탕화면이 동기화된 환경(회사 PC에
    흔함)에서도 정확히 잡아내도록 레지스트리 경로를 최우선으로 확인하고,
    실패하면 OneDrive 환경변수 기반 추정으로 폴백한다. 어디에도 없으면
    스크립트가 있는 폴더에 저장(항상 성공)."""
    reg_path = _registry_desktop_path()
    if reg_path:
        return reg_path
    candidates = []
    onedrive = os.environ.get('OneDrive') or os.environ.get('OneDriveConsumer') or os.environ.get('OneDriveCommercial')
    if onedrive:
        candidates.append(os.path.join(onedrive, '바탕 화면'))
        candidates.append(os.path.join(onedrive, 'Desktop'))
    home = os.path.expanduser('~')
    candidates.append(os.path.join(home, '바탕 화면'))
    candidates.append(os.path.join(home, 'Desktop'))
    for c in candidates:
        if os.path.isdir(c):
            return c
    # 바탕화면을 못 찾으면 스크립트 실행 폴더에 저장 (실패보다 나음)
    try:
        return os.path.dirname(os.path.abspath(__file__))
    except NameError:
        return os.getcwd()

def record_and_compare(year, month, total_flights, total_ferry, daily):
    """이번 조회 결과를 이력 파일에 기록하고, 같은 달의 직전 조회와 비교한다.
    기안 등에 '예정 대비 실제 변동(비운항/다이버트 페리 등)'을 참고자료로 쓰기 위함.
    daily: {'YYYY-MM-DD': [편수, 페리편수]}. 조회 기간이 달라도 두 번 모두 조회된 날짜끼리만 비교한다.
    이력 파일 저장/읽기가 실패해도 조회 자체에는 영향 주지 않는다."""
    hist_path = os.path.join(get_desktop_path(), '편조점검_이력.json')
    key = f"{year}-{month:02d}"
    history = {}
    try:
        if os.path.isfile(hist_path):
            history = json.load(open(hist_path, encoding='utf-8'))
    except Exception:
        history = {}

    prev_list = history.get(key, [])
    diff_msg = None
    if prev_list:
        prev = prev_list[-1]
        prev_daily = prev.get('daily') or {}
        common = sorted(set(prev_daily) & set(daily))
        if common:
            d_fl = sum(daily[d][0] - prev_daily[d][0] for d in common)
            d_fr = sum(daily[d][1] - prev_daily[d][1] for d in common)
            sgn = lambda n: f"+{n}" if n >= 0 else str(n)
            diff_msg = (f"지난 조회({prev.get('timestamp','?')}) 대비 총편수 {sgn(d_fl)}편, 페리 {sgn(d_fr)}편 "
                        f"(두 번 모두 조회된 {int(common[0][-2:])}일~{int(common[-1][-2:])}일 중 {len(common)}일 기준)")
        else:
            diff_msg = (f"지난 조회({prev.get('timestamp','?')})와 겹치는 날짜별 기록이 없어 비교하지 않음 "
                        f"(다음 조회부터 비교됩니다)")
    else:
        diff_msg = "이번 달 첫 조회 기록 (다음 조회부터 직전 대비 증감이 표시됩니다)"

    prev_list.append({
        'timestamp': datetime.now().strftime('%Y-%m-%d %H:%M'),
        'total_flights': total_flights,
        'total_ferry': total_ferry,
        'daily': daily,
    })
    history[key] = prev_list[-12:]  # 달마다 최근 12회까지만 보관
    try:
        json.dump(history, open(hist_path, 'w', encoding='utf-8'), ensure_ascii=False, indent=2)
    except Exception:
        pass  # 저장 실패해도(파일 잠김 등) 조회 결과 자체는 정상 반환
    return diff_msg

def is_real(v):
    return not v.get('note', False)

def count_issue_days(all_results):
    """규정위반이나 내부위반이 있는 날짜 수 (참고 표시만 있는 날은 제외)"""
    return sum(1 for _, vs, ivs in all_results if vs or any(is_real(v) for v in ivs))

def save_excel(all_results, year, month, total_flights=0, total_ferry=0, skipped=None, out_path=None):
    """skipped: [(날짜, 사유)] 조회하지 못한 날짜"""
    skipped = skipped or []
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"{year}년{month:02d}월_위반사항"

    # 엑셀 화면 색상: 북마클릿(다크 UI)에 쓰던 진한 배경색을 그대로 가져다 써서
    # 기본 검정 글씨와 대비가 낮아 "색이 이상하다"는 지적을 받음 → 엑셀에서
    # 흔히 쓰는 옅은 배경 + 진한 글씨 조합(가독성/인쇄 모두 고려)으로 교체.
    hdr_font = Font(name='맑은 고딕', bold=True, color='FFFFFF', size=10)
    hdr_fill  = PatternFill('solid', start_color='1F3864')
    v_fill    = PatternFill('solid', start_color='FFC7CE')  # 규정위반: 옅은 빨강
    v_font    = Font(name='맑은 고딕', size=10, color='9C0006')  # 진한 빨강 글씨
    i_fill    = PatternFill('solid', start_color='FFEB9C')  # 내부위반: 옅은 노랑
    i_font    = Font(name='맑은 고딕', size=10, color='9C6500')  # 진한 갈색 글씨
    n_fill    = PatternFill('solid', start_color='DDEBF7')  # 참고: 옅은 파랑
    n_font    = Font(name='맑은 고딕', size=10, color='1F3864')  # 진한 남색 글씨
    center = Alignment(horizontal='center', vertical='center')
    wrap   = Alignment(wrap_text=True, vertical='center')
    thin_border = Border(*[Side(style='thin', color='D9D9D9')] * 4)  # 셀 구분용 옅은 회색 테두리

    DETAIL_W, PAIR_W = 32, 28  # 위반유형/페어링 컬럼 너비 (아래 행높이 계산에도 사용)

    # 긴 내용이 줄바꿈되어도 잘리지 않도록, 텍스트 길이 기준으로 필요한 줄 수만큼
    # 행높이를 늘려준다 (한글은 폭이 넓어 한 줄에 들어가는 글자 수를 보수적으로 잡음).
    def row_height(detail, pair):
        def lines(text, col_w):
            per_line = max(1, int(col_w / 1.9))
            n = len(str(text or ''))
            return -(-n // per_line) if n else 1  # 올림 나눗셈
        max_lines = max(lines(detail, DETAIL_W), lines(pair, PAIR_W))
        return max(16, max_lines * 15 + 5)

    headers = ['날짜', '구분', '편명', '위반유형', '페어링', '공항', '국내/국제']
    widths  = [12, 8, 12, DETAIL_W, PAIR_W, 8, 10]
    for col, (h, w) in enumerate(zip(headers, widths), 1):
        c = ws.cell(1, col, h)
        c.font, c.fill, c.alignment, c.border = hdr_font, hdr_fill, center, thin_border
        ws.column_dimensions[c.column_letter].width = w
    ws.row_dimensions[1].height = 20
    ws.freeze_panes = 'A2'  # 아래로 스크롤해도 헤더가 항상 보이게

    row_idx = 2
    total_v = total_i = 0

    for date_str, violations, internalV in all_results:
        for v in violations:
            ws.cell(row_idx, 1, date_str).alignment = center
            ws.cell(row_idx, 2, '🚨규정위반').alignment = center
            ws.cell(row_idx, 3, v['fl']).alignment = center
            ws.cell(row_idx, 4, v['detail']).alignment = wrap
            ws.cell(row_idx, 5, v['pair']).alignment = wrap
            ws.cell(row_idx, 6, v.get('ap','')).alignment = center
            ws.cell(row_idx, 7, '국내선' if v.get('dom') else '국제선').alignment = center
            for col in range(1, 8):
                ws.cell(row_idx, col).fill = v_fill
                ws.cell(row_idx, col).font = v_font
                ws.cell(row_idx, col).border = thin_border
            ws.row_dimensions[row_idx].height = row_height(v['detail'], v['pair'])
            row_idx += 1
            total_v += 1

        for v in internalV:
            is_note = v.get('note', False)
            fill = n_fill if is_note else i_fill
            rfont = n_font if is_note else i_font
            ws.cell(row_idx, 1, date_str).alignment = center
            ws.cell(row_idx, 2, 'ℹ️참고' if is_note else '⚠️내부위반').alignment = center
            ws.cell(row_idx, 3, v['fl']).alignment = center
            ws.cell(row_idx, 4, v['detail']).alignment = wrap
            ws.cell(row_idx, 5, v['pair']).alignment = wrap
            ws.cell(row_idx, 6, v.get('ap','')).alignment = center
            ws.cell(row_idx, 7, '국내선' if v.get('dom') else '국제선').alignment = center
            for col in range(1, 8):
                ws.cell(row_idx, col).fill = fill
                ws.cell(row_idx, col).font = rfont
                ws.cell(row_idx, col).border = thin_border
            ws.row_dimensions[row_idx].height = row_height(v['detail'], v['pair'])
            row_idx += 1
            if not is_note:
                total_i += 1

    if row_idx == 2:
        ws.cell(2, 1, '⚠️ 조회된 날짜에는 위반사항 없음 (조회하지 못한 날짜는 요약 시트 확인)' if skipped else '✅ 위반사항 없음')
        ws.cell(2, 1).font = Font(name='맑은 고딕', bold=True, color='4ADE80', size=11)
    else:
        ws.auto_filter.ref = f"A1:{ws.cell(1, len(headers)).column_letter}{row_idx - 1}"

    ws2 = wb.create_sheet('요약')
    ws2['A1'] = f"{year}년 {month:02d}월 편조점검 결과"
    ws2['A1'].font = Font(name='맑은 고딕', bold=True, size=13)
    ws2['A3'] = '총 운항편수'
    ws2['B3'] = total_flights
    ws2['B3'].font = Font(bold=True)
    ws2['A4'] = '  - 페리(F) 편수'
    ws2['B4'] = total_ferry
    ws2['A5'] = '위반 발생일수'
    ws2['B5'] = count_issue_days(all_results)
    ws2['A6'] = '규정위반 건수'
    ws2['B6'] = total_v
    ws2['B6'].font = Font(color='C00000' if total_v else '2E7D32', bold=True)
    ws2['A7'] = '내부위반 건수'
    ws2['B7'] = total_i
    ws2['B7'].font = Font(color='B45F06' if total_i else '2E7D32', bold=True)
    ws2['A8'] = '생성일시'
    ws2['B8'] = datetime.now().strftime('%Y-%m-%d %H:%M')
    ym = f"{year}-{month:02d}"
    sp_key = get_sp_lists(ym)[2]
    ws2['A9'] = '세이프티 명단 기준'
    ws2['B9'] = sp_key if sp_key == ym else f'{sp_key} ({ym} 명단 없음, 확인 필요)'
    ws2['B9'].font = Font(color='2E7D32' if sp_key == ym else 'C00000', bold=True)
    ws2['A10'] = '조회 못 한 날짜'
    ws2['B10'] = len(skipped)
    ws2['B10'].font = Font(color='C00000' if skipped else '2E7D32', bold=True)
    for i, (d, why) in enumerate(skipped):
        ws2.cell(11 + i, 1, d)
        ws2.cell(11 + i, 2, why)
    ws2.column_dimensions['A'].width = 20
    ws2.column_dimensions['B'].width = 40
    for row in ws2.iter_rows(min_row=3, max_row=10 + len(skipped)):
        for cell in row:
            # 글꼴만 통일하고 굵기와 색은 유지
            cell.font = Font(name='맑은 고딕', size=11, bold=cell.font.b, color=cell.font.color)

    if out_path is None:
        out_path = os.path.join(get_desktop_path(), f"편조점검_{year}{month:02d}.xlsx")
    wb.save(out_path)
    return out_path, total_v, total_i

def resolve_out_path(year, month):
    """결과 파일 경로. 같은 이름의 파일이 엑셀에서 열려 있으면 시각을 붙인 새 이름을 쓴다."""
    path = os.path.join(get_desktop_path(), f"편조점검_{year}{month:02d}.xlsx")
    if os.path.isfile(path):
        try:
            with open(path, 'r+b'):
                pass
        except OSError:
            path = path[:-5] + datetime.now().strftime('_%H%M%S') + '.xlsx'
    return path

def get_target_month():
    """이번 달 / 다음 달 선택 팝업"""
    root = tk.Tk()
    root.withdraw()
    today = datetime.now()
    this_y, this_m = today.year, today.month
    if this_m == 12:
        next_y, next_m = this_y + 1, 1
    else:
        next_y, next_m = this_y, this_m + 1

    answer = messagebox.askquestion(
        "조회 월 선택",
        f"조회할 월을 선택하세요.\n\n"
        f" [예] 다음 달 ({next_y}년 {next_m:02d}월, 1일~말일)\n"
        f" [아니오] 이번 달 ({this_y}년 {this_m:02d}월, 오늘~말일)",
        icon="question"
    )
    root.destroy()

    if answer == "yes":
        last = calendar.monthrange(next_y, next_m)[1]
        return next_y, next_m, 1, last
    else:
        last = calendar.monthrange(this_y, this_m)[1]
        return this_y, this_m, today.day, last

async def main():
    print('='*50)
    print(f'✈  편조점검 월간 자동 조회 {VERSION}')
    print(f'    ({UPDATED}) | 문의: 승무계획팀')
    print('='*50)

    year, month, start_day, last_day = get_target_month()
    print(f"\n조회 대상: {year}년 {month:02d}월 ({start_day}일 ~ {last_day}일)\n")

    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=HEADLESS, args=[
            '--disable-blink-features=AutomationControlled',
            '--no-sandbox', '--window-size=1280,800'
        ])
        context = await browser.new_context(
            locale='ko-KR', timezone_id='Asia/Seoul',
            viewport={'width': 1280, 'height': 800}
        )
        page = await context.new_page()

        await page.goto(CMS_URL, wait_until='domcontentloaded', timeout=20000)
        print('브라우저가 열렸습니다.')
        print('CMS에 로그인 후 엔터를 눌러주세요...')
        await asyncio.get_event_loop().run_in_executor(None, input, '  [로그인 완료 후 엔터] ')

        all_results = []
        total_flights = 0
        total_ferry = 0
        daily = {}      # 날짜별 편수 (직전 조회와 비교용)
        skipped = []    # 조회하지 못한 날짜와 사유
        out_path = resolve_out_path(year, month)

        def save_progress():
            # 날짜마다 저장해 중간에 멈춰도 그때까지의 결과가 남게 함
            nonlocal out_path
            for _ in range(2):
                try:
                    save_excel(all_results, year, month, total_flights, total_ferry, skipped, out_path)
                    return
                except OSError as e:
                    err = e
                    out_path = resolve_out_path(year, month)
            print(f'   ⚠️ 중간 저장 실패: {err}')

        for day in range(start_day, last_day + 1):
            global _current_schedule_date
            date_str = f"{year}/{month:02d}/{day:02d}"
            ym = f"{year}-{month:02d}"
            _current_schedule_date = f"{year}-{month:02d}-{day:02d}"
            sp_ban, sp_ok, sp_key = get_sp_lists(ym)
            if sp_key != ym and not globals().get('_sp_warned'):
                globals()['_sp_warned'] = True
                print(f'\n⚠️  {ym} 세이프티 명단이 rules.json 에 없어 {sp_key} 명단으로 판정합니다. 확인 필요\n')
            url = f"{CMS_URL}?d={year}-{month:02d}-{day:02d}&s=true&e=true&a=true"
            print(f"[{day:02d}/{last_day}] {date_str} 조회 중...", end=' ', flush=True)

            try:
                await page.goto(url, wait_until='networkidle', timeout=30000)
                await page.wait_for_timeout(2500)

                body = await page.inner_text('body')
                if 'SESSION EXPIRED' in body or 'logout' in page.url:
                    print('⚠️ 세션 만료 → 재로그인 후 엔터')
                    await asyncio.get_event_loop().run_in_executor(None, input, '  [재로그인 후 엔터] ')
                    await page.goto(url, wait_until='networkidle', timeout=30000)
                    await page.wait_for_timeout(2500)

                html = await page.content()
                row_objs = parse_table(html)

                if not row_objs:
                    print('데이터 없음 (스킵)')
                    skipped.append((date_str, '데이터 없음'))
                    save_progress()
                    continue

                blocks = parse_blocks(row_objs)
                violations, internalV, daily_total, daily_ferry = check(blocks, sp_ban, sp_ok)
                if not daily_total:
                    # 편명을 하나도 읽지 못했으면 점검된 것이 아님 (로그인 화면, 화면 구조 변경 등)
                    print('⚠️ 편명 0편 (점검 안 됨, 로그인과 화면 확인 필요)')
                    skipped.append((date_str, '편명 0편, 운항이 없는 날이 아니면 로그인과 화면 확인 필요'))
                    save_progress()
                    continue
                total_flights += daily_total
                total_ferry += daily_ferry
                daily[_current_schedule_date] = [daily_total, daily_ferry]
                ferry_txt = f", 페리 {daily_ferry}편" if daily_ferry else ''

                if violations or internalV:
                    all_results.append((date_str, violations, internalV))
                    n_int = sum(1 for v in internalV if not v.get('note'))
                    n_note = len(internalV) - n_int
                    note_txt = f" / ℹ️ 참고 {n_note}건" if n_note else ''
                    print(f"🚨 규정위반 {len(violations)}건 / ⚠️ 내부위반 {n_int}건{note_txt} (총 {daily_total}편{ferry_txt})")
                    for v in violations:
                        ap = f" ({v['ap']})" if v.get('ap') else ''
                        print(f"    🚨 [{v['fl']}] {v['detail']}{ap} | {v['pair']}")
                    for v in internalV:
                        icon = 'ℹ️ ' if v.get('note') else '⚠️ '
                        print(f"    {icon} [{v['fl']}] {v['detail']} | {v['pair']}")
                else:
                    print(f'✅ 이상없음 (총 {daily_total}편{ferry_txt})')

                save_progress()
                await page.wait_for_timeout(1200)

            except PWTimeout:
                print('⏱️ 타임아웃 (스킵)')
                if _current_schedule_date not in daily:
                    skipped.append((date_str, '타임아웃'))
                    save_progress()
            except Exception as e:
                print(f'💥 오류: {e}')
                if _current_schedule_date not in daily:
                    why = re.sub(r'\x1b\[[0-9;]*m|[\x00-\x1f]', ' ', str(e))[:100]
                    skipped.append((date_str, f'오류: {why}'))
                    save_progress()

        await browser.close()

    diff_msg = record_and_compare(year, month, total_flights, total_ferry, daily)

    def print_skipped():
        if skipped:
            print(f'\n⚠️  조회하지 못한 날짜 {len(skipped)}일 (점검되지 않았으니 따로 확인 필요)')
            for d, why in skipped:
                print(f'    {d}: {why}')

    if not all_results:
        if skipped:
            print(f'\n⚠️  {year}년 {month:02d}월: 조회된 날짜에는 위반사항 없음')
        else:
            print(f'\n✅ {year}년 {month:02d}월 전체 위반사항 없음')
        print(f'   ✈️  이번 달 총 운항편수: {total_flights}편 (페리 {total_ferry}편 포함)')
        print(f'   📊 {diff_msg}')
        print_skipped()
        if skipped:
            try:
                out_path, _, _ = save_excel(all_results, year, month, total_flights, total_ferry, skipped, out_path)
            except OSError:
                # 조회 중에 결과 파일을 열어 둔 경우 새 이름으로 저장
                out_path, _, _ = save_excel(all_results, year, month, total_flights, total_ferry, skipped,
                                                        resolve_out_path(year, month))
            print(f'\n저장 완료: {out_path}')
            try:
                os.startfile(out_path)
            except Exception as e:
                print(f'(파일을 자동으로 여는 데 실패했습니다: {e} — 위 경로에서 직접 열어주세요)')
        input('\n엔터 누르면 종료...')
        return

    try:
        out_path, total_v, total_i = save_excel(all_results, year, month, total_flights, total_ferry, skipped, out_path)
    except OSError:
        # 조회 중에 결과 파일을 열어 둔 경우 새 이름으로 저장
        out_path, total_v, total_i = save_excel(all_results, year, month, total_flights, total_ferry, skipped,
                                                resolve_out_path(year, month))
    print(f'\n{"="*50}')
    print(f'✅ 조회 완료: {count_issue_days(all_results)}일 위반 발생 ({start_day}일~{last_day}일)')
    print(f'   ✈️  이번 달 총 운항편수: {total_flights}편 (페리 {total_ferry}편 포함)')
    print(f'   📊 {diff_msg}')
    print(f'   🚨 규정위반: {total_v}건')
    print(f'   ⚠️  내부위반: {total_i}건')
    print_skipped()
    print(f'\n저장 완료: {out_path}')
    try:
        os.startfile(out_path)  # 저장 위치를 못 찾아 헤매지 않도록 자동으로 열어줌
    except Exception as e:
        print(f'(파일을 자동으로 여는 데 실패했습니다: {e} — 위 경로에서 직접 열어주세요)')
    input('\n엔터 누르면 종료...')

if __name__ == '__main__':
    asyncio.run(main())
