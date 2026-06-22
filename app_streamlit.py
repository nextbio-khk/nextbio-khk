"""
브루젠 고객 분석 대시보드 (경량 독립 버전)
실행: python -m streamlit run app_streamlit.py
"""

import streamlit as st
import streamlit.components.v1 as components
import pandas as pd
import os, re, pickle
import plotly.express as px
from pathlib import Path
import datetime
import openpyxl

# components.html(iframe+부모DOM 조작)은 카드 클릭/라벨색칠에 꼭 필요해 유지한다.
# 그래서 Streamlit이 매번 찍는 'Please replace ...' deprecation 안내(터미널 잡음)만 한 번 걸러낸다.
import logging as _logging, warnings as _warnings
def _silence_st_deprecation():
    _root = _logging.getLogger()
    if getattr(_root, '_dep_silenced', False):
        return
    _BAD = ('Please replace', 'will be removed after')
    class _DepFilter(_logging.Filter):
        def filter(self, rec):
            try:
                return not any(b in rec.getMessage() for b in _BAD)
            except Exception:
                return True
    _f = _DepFilter()
    _targets = {_root, _logging.getLogger('streamlit')}
    for _nm in list(_logging.root.manager.loggerDict):
        if _nm.startswith('streamlit'):
            _targets.add(_logging.getLogger(_nm))
    for _lg in _targets:
        _lg.addFilter(_f)
        for _h in list(getattr(_lg, 'handlers', [])):
            _h.addFilter(_f)
    _warnings.filterwarnings('ignore', message=r'.*components\.v1\.html.*')
    _root._dep_silenced = True
_silence_st_deprecation()

PAGE_CSS = """
<style>
[data-testid="stMetricValue"]  { font-size:1.25rem; font-weight:700; }
[data-testid="stMetricLabel"]  { font-size:0.8rem;  color:#888; }
[data-testid="stTabs"] button p { font-size:1.05rem; font-weight:600; }
[data-testid="stTabs"]           { margin-top:1.6rem; }
[data-testid="stTabs"] > div:first-child { border-bottom: 2px solid #e2e8f0; padding-bottom:0; }
[data-testid="stTabs"] button    { padding: 10px 20px; }
/* 기본 사이드바 nav 숨김 */
[data-testid="stSidebarNav"] { display: none !important; }
/* 커스텀 nav 버튼 스타일 */
[data-testid="stSidebar"] [data-testid="stPageLink"] a {
    display: flex; align-items: center; gap: 8px;
    padding: 9px 14px; border-radius: 8px; margin: 2px 0;
    font-size: 0.92rem; font-weight: 500; color: #374151;
    text-decoration: none; transition: background 0.15s;
}
[data-testid="stSidebar"] [data-testid="stPageLink"] a:hover {
    background: #f3f4f6;
}
[data-testid="stSidebar"] [data-testid="stPageLink-active"] a {
    background: #f4f0ff; color: #7B2FBE; font-weight: 700;
}
</style>
"""

def _page_setup(title="브루젠 고객 분석"):
    """페이지 공통 설정 (set_page_config + CSS). 각 페이지에서 첫 st 호출로 사용."""
    st.set_page_config(page_title=title, page_icon=None, layout="wide",
                       initial_sidebar_state="expanded")
    st.markdown(PAGE_CSS, unsafe_allow_html=True)


def sidebar_menu():
    """모든 페이지 공통 사이드바 메뉴."""
    st.caption("메뉴")
    st.page_link("app_streamlit.py",        label="📊 종합 현황")
    st.page_link("pages/회원_분석.py",       label="🧩 회원 분석")
    st.page_link("pages/상품_분석.py",       label="📦 상품 분석")
    st.page_link("pages/프로모션_분석.py",   label="📈 프로모션 분석")
    st.page_link("pages/B2B_업체관리.py",     label="🏢 B2B 업체관리")


REPORT_START = pd.Timestamp('2025-08-01')
CACHE_SCHEMA = 11  # o/m 스키마 버전 — 컬럼/시트 구조 변경 시 +1 하면 캐시 자동 재생성
GRADE_COLOR  = {'사업자': '#7B2FBE', '일반': '#1565C0', '임직원': '#888888', '비회원': '#E57373'}
RISK_EMOJI   = {
    '양호':     '🟢 양호',
    '주의':     '🟡 주의',
    '이탈위험': '🔴 이탈위험',
    '재구매필요':'🟠 재구매필요',
    '신규':     '⚪ 신규',
    '-':        '-',
}
NONE_VALS    = {'', 'nan', 'None', 'NaN', 'none', 'null', 'NULL', 'NaT', 'nat'}


# ═══════════════════════════════════════════════════════════════
# 유틸
# ═══════════════════════════════════════════════════════════════
def gcol(df, *names):
    for n in names:
        for c in df.columns:
            if n in str(c):
                return c
    return None

def to_num(s):
    return pd.to_numeric(
        s.astype(str).str.replace(',', '', regex=False).str.strip(),
        errors='coerce').fillna(0)

def fmt_d(v):
    s = str(v).strip()
    return s[:10] if s not in NONE_VALS else '-'

def fmt_m(v):
    try:
        n = int(float(v))
        return f'{n:,}원' if n > 0 else '-'
    except:
        return '-'

def clean_str(v):
    s = str(v).strip()
    return '-' if s in NONE_VALS else s

def _fmt_phone(v):
    """전화번호 표시용 정리: 숫자만 추출 후 010-XXXX-XXXX 형태로.
    카페24 추출본은 앞자리 0이 떨어진 경우(1056556492)가 많아 보정한다."""
    s = re.sub(r'[^0-9]', '', str(v))
    if len(s) < 9:            # '0', 빈값 등 잡값 제거
        return ''
    if len(s) == 10 and s.startswith('10'):   # 0 떨어진 휴대폰 (1056556492)
        s = '0' + s
    elif len(s) == 9 and not s.startswith('0'):  # 0 떨어진 9자리 지역번호 추정
        s = '0' + s
    if len(s) == 11 and s.startswith('010'):
        return f'{s[:3]}-{s[3:7]}-{s[7:]}'
    if len(s) == 10 and s.startswith('02'):    # 서울 지역번호
        return f'{s[:2]}-{s[2:6]}-{s[6:]}'
    if len(s) == 9 and s.startswith('02'):
        return f'{s[:2]}-{s[2:5]}-{s[5:]}'
    if len(s) == 10:
        return f'{s[:3]}-{s[3:6]}-{s[6:]}'
    return s

def grade_label(g: str) -> str:
    s = str(g)
    if '임직원' in s: return '임직원'
    if '사업자' in s: return '사업자'
    if '비회원' in s: return '비회원'
    return '일반'


# ═══════════════════════════════════════════════════════════════
# 상품명 정규화
# ═══════════════════════════════════════════════════════════════
@st.cache_data(show_spinner=False)
def _load_pmap():
    base = Path(__file__).parent / '기준표.xlsx'
    if not base.exists():
        return []
    try:
        df = pd.read_excel(base, dtype=str).dropna(how='all')
        df.columns = [str(c).strip() for c in df.columns]
        nc = gcol(df, '품명', '상품명')
        rc = gcol(df, '대표명', '대표')
        if not nc or not rc:
            return []
        rows = [(str(r[nc]).strip(), str(r[rc]).strip())
                for _, r in df.iterrows()
                if str(r[nc]).strip() and str(r[rc]).strip()]
        rows.sort(key=lambda x: len(x[0]), reverse=True)
        return rows
    except:
        return []

# ── 키워드 기반 상품명 자동 분류 테이블 ─────────────────────────
PRODUCT_RULES = [
    (['에티오피아', '원액', '200'],        '브루젠 에티오피아 원액 200ml'),
    (['과테말라',   '원액', '200'],        '브루젠 과테말라 원액 200ml'),
    (['디카페인',   '원액', '200'],        '브루젠 디카페인 원액 200ml'),
    (['클래식',     '원액', '200'],        '브루젠 클래식 원액 200ml'),
    (['시그니처',   '원액', '200'],        '브루젠 시그니처 원액 200ml'),
    (['디카페인',   '커피', '10개입'],     '브루젠 디카페인 커피(10개입)'),
    (['시그니처',   '커피', '10개입'],     '브루젠 시그니처 커피(10개입)'),
    (['클래식',     '블렌드', '1kg'],      '브루젠 로스팅 원두 1kg - 클래식 블렌드'),
    (['에센셜',     '블렌드', '1kg'],      '브루젠 로스팅 원두 1kg - 에센셜 블렌드'),
    (['시그니처',   '블렌드', '1kg'],      '브루젠 로스팅 원두 1kg - 시그니처 블렌드'),
    (['클래식',     '블렌드', '200g'],     '브루젠 로스팅 원두 200g - 클래식 블렌드'),
    (['에센셜',     '블렌드', '200g'],     '브루젠 로스팅 원두 200g - 에센셜 블렌드'),
    (['시그니처',   '블렌드', '200g'],     '브루젠 로스팅 원두 200g - 시그니처 블렌드'),
]

def map_product(name: str) -> str:
    s = str(name).strip()
    if not s or s in ('nan', 'None'):
        return s
    s_c = re.sub(r'^\s*\[[^\]]*\]\s*', '', s).strip()
    s_c = re.sub(r'\s*\(20brix\)', '', s_c, flags=re.IGNORECASE).strip()
    s_c = re.sub(r'^콜드브루\s+', '', s_c).strip()
    s_c = re.sub(r'\s*스페셜', '', s_c).strip()
    s_c = re.sub(r'(로스팅\s+원두)\s+1\s*kg', r'\1 1kg', s_c)
    s_c = re.sub(r'(로스팅\s+원두)\s+200\s*g', r'\1 200g', s_c)

    s_flat = s_c.replace(' ', '').replace('\xa0', '')
    for keywords, standard_name in PRODUCT_RULES:
        if all(kw.replace(' ', '') in s_flat for kw in keywords):
            return standard_name

    s_b = ('브루젠 ' + s_c) if s_c and not s_c.startswith('브루젠') else s_c
    pmap = _load_pmap()
    for pn, rn in pmap:
        if pn in s or pn in s_c or pn in s_b:
            return rn
    if s_c and len(s_c) >= 5:
        for pn, rn in pmap:
            if pn.endswith(s_c) or rn.endswith(s_c):
                return rn
    norm = re.sub(r'\s*\([^)]*\)\s*$', '', s_c).strip()
    return ('브루젠 ' + norm if norm and not norm.startswith('브루젠') else norm) or s_c


# ═══════════════════════════════════════════════════════════════
# Excel 직접 로딩 (read_only 고속 버전)
# ═══════════════════════════════════════════════════════════════
def _get_sheet_names(path: str) -> list:
    """파일 전체 파싱 없이 시트 이름만 빠르게 가져옴"""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    names = wb.sheetnames
    wb.close()
    return names

def _read_sheet_fast(path: str, sheet_name: str) -> pd.DataFrame:
    """openpyxl read_only 스트리밍 모드로 특정 시트만 빠르게 읽기"""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet_name]
    rows = list(ws.values)
    wb.close()
    if not rows:
        return pd.DataFrame()
    cols = [str(c).strip() if c is not None else '' for c in rows[0]]
    return pd.DataFrame(rows[1:], columns=cols).dropna(how='all')

def _resolve_sheets(path: str):
    """시트 이름 목록에서 주문/회원 시트 확정"""
    sheets = _get_sheet_names(path)
    # '전체'+'주문' 들어간 시트 = 주문 원장. 고정분 + 신규분(예: '전체 주문 내역 (2)')
    # 모두 읽어 합친다. (회원별 주문내역 등은 '전체'가 없어 자동 제외)
    order_sheets = [s for s in sheets if '주문' in s and '원본' not in s]
    if not order_sheets:
        order_sheets = [sheets[-1]]
    member_sheet = (
        '회원정보' if '회원정보' in sheets
        else next((s for s in sheets if '회원별' in s or '누적' in s), None) or sheets[0]
    )
    login_sheets = [s for s in sheets if '회원정보' in s]
    return order_sheets, member_sheet, login_sheets


def _ws_to_df(ws) -> pd.DataFrame:
    """워크시트 → DataFrame. 시트 범위가 부풀려져(빈 행 수만 개) 있어도
    빈 행이 길게 이어지면 거기서 멈춰 빠르게 읽는다 + 빈 꼬리 컬럼 제거."""
    rows, empty_run = [], 0
    for r in ws.iter_rows(values_only=True):
        if r is None or all(c is None for c in r):
            empty_run += 1
            if empty_run >= 100:      # 빈 행 100개 연속이면 데이터 끝으로 간주
                break
            continue
        empty_run = 0
        rows.append(r)
    if not rows:
        return pd.DataFrame()
    hdr = [str(c).strip() if c is not None else '' for c in rows[0]]
    last = max((i for i, c in enumerate(hdr) if c), default=len(hdr) - 1)
    hdr = hdr[:last + 1]            # 헤더 뒤 빈 컬럼(255열까지 부푼 경우 등) 잘라냄
    w = len(hdr)
    body = [list(r[:w]) + [None] * (w - len(r)) for r in rows[1:]]
    return pd.DataFrame(body, columns=hdr).dropna(how='all')


def _read_workbook(path: str):
    """⚡성능 핵심: 워크북을 '한 번만' 열어서 필요한 시트를 전부 읽어옴.
    (예전엔 시트마다 파일을 새로 열어서 44MB 파일을 6번씩 여느라 느렸음)"""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    names = list(wb.sheetnames)
    # '주문' 들어간 시트 = 주문 원장 (전체 주문 내역 / 자사몰 주문내역 / 사업자몰 주문내역).
    # '원본'(raw 백업)은 제외. 시트 이름으로 자사몰/사업자몰 채널을 구분한다.
    order_sheets = [s for s in names if '주문' in s and '원본' not in s] or [names[-1]]
    # 회원 시트: '회원정보'(자사몰) + '사업자몰 회원정보' 등 '회원정보' 들어간 시트 전부.
    # 자사몰('회원정보')을 앞에 둬서 중복 아이디는 자사몰(회원등급 정보 있음) 행 우선.
    member_sheets = [s for s in names if '회원정보' in s]
    if not member_sheets:
        member_sheets = [next((s for s in names if '회원별' in s or '누적' in s), None) or names[0]]
    member_sheets = sorted(member_sheets, key=lambda s: (s != '회원정보', s))
    login_sheets = list(member_sheets)
    needed = list(dict.fromkeys(order_sheets + member_sheets))
    data = {s: _ws_to_df(wb[s]) for s in needed}
    wb.close()
    return data, order_sheets, member_sheets, login_sheets


def _collect_member_ids(data: dict, member_sheets) -> set:
    """회원 시트(자사몰+사업자몰) 전체의 아이디 집합. 주문 '비회원' 오분류 보정용."""
    if isinstance(member_sheets, str):
        member_sheets = [member_sheets]
    ids = set()
    for s in member_sheets:
        df = data.get(s, pd.DataFrame())
        idc = gcol(df, '아이디')
        if idc:
            ids |= set(df[idc].astype(str).str.strip())
    return ids - (set(NONE_VALS) | {''})


def _read_orders(data: dict, order_sheets: list, member_ids=None):
    """미리 읽어둔 주문 시트들(고정분+신규분)을 처리 후 하나로 합침"""
    parts, row_counts = [], {}
    for s in order_sheets:
        raw = data.get(s, pd.DataFrame())
        row_counts[s] = len(raw)
        if len(raw):
            df = _process_order_df(raw, member_ids)
            # 시트 이름으로 채널 태그 ('사업자몰 주문내역' → 사업자몰, 그 외 → 자사몰)
            df['__channel__'] = '사업자몰' if '사업자몰' in s else '자사몰'
            parts.append(df)
    if not parts:
        return pd.DataFrame(), row_counts
    o = pd.concat(parts, ignore_index=True)
    return o, row_counts


def _process_order_df(o_raw: pd.DataFrame, member_ids=None) -> pd.DataFrame:
    """원시 주문 DataFrame에 컬럼 변환 적용 (map_product 포함)"""
    o = o_raw.copy()
    o.columns = [str(c).strip() for c in o.columns]

    oid   = gcol(o, '아이디')
    prod  = gcol(o, '주문상품명(옵션포함)', '주문상품명')
    pay   = gcol(o, '실결제', '최종 실결제금', '최종실결제금')
    dated = gcol(o, '주문일')
    noc   = gcol(o, '주문번호')

    o['__id__']       = o[oid].astype(str).str.strip()  if oid   else ''
    o['__product__']  = o[prod].apply(map_product)       if prod  else ''
    o['__pay__']      = to_num(o[pay])                   if pay   else 0
    o['__date__']     = pd.to_datetime(o[dated].astype(str), errors='coerce') if dated else pd.NaT
    o['__order_no__'] = o[noc].astype(str).str.strip()  if noc   else ''
    recc = gcol(o, '수령인', '받는분', '받는사람', '수취인')
    o['__recipient__'] = o[recc].astype(str).str.strip() if recc else ''

    # 할인 사용 여부용: 쿠폰 할인 + 적립금 사용액 합산
    coup = gcol(o, '쿠폰 할인금액', '쿠폰할인금액', '쿠폰할인')
    pts  = gcol(o, '사용한 적립금액', '적립금 사용', '적립금사용')
    o['__coupon__'] = (to_num(o[coup]) if coup else 0) + (to_num(o[pts]) if pts else 0)

    grdc = gcol(o, '회원등급')
    o['__order_grade__'] = o[grdc].astype(str).str.strip() if grdc else ''

    # 비회원: 수령인 기반 합성 ID 부여
    # 단, 아이디가 회원 명단(자사몰+사업자몰 회원정보)에 있으면 진짜 회원이므로 제외한다.
    # (사업자몰 주문시트의 회원등급 수식이 자사몰 회원정보만 조회 → 사업자몰 전용 회원을
    #  '비회원'으로 잘못 찍는 문제 보정)
    bm_mask = o['__order_grade__'].str.contains('비회원', na=False)
    if member_ids:
        bm_mask = bm_mask & ~o['__id__'].isin(member_ids)
    rec_vals = o.loc[bm_mask, '__recipient__'].fillna('알수없음').str.strip()
    rec_vals = rec_vals.where(rec_vals != '', '알수없음')
    o.loc[bm_mask, '__id__'] = '비회원_' + rec_vals

    qtc = gcol(o, '수량', '주문수량', '수량(EA)', '주문 수량')
    if qtc:
        qty = to_num(o[qtc])
        o['__qty__'] = qty
        o['__item__'] = (o['__product__']
                       + '(' + qty.astype(int).astype(str) + '개)')
    else:
        o['__qty__'] = 1
        o['__item__'] = o['__product__'].copy()

    # 깨진 행 제거: 엑셀 수식 오류(#N/A 등)로 주문번호·상품명이 망가진 행은 실제 주문이 아님
    _bad = (o['__order_no__'].astype(str).str.contains('#', na=False) |
            o['__product__'].astype(str).str.contains('#N/A', na=False))
    o = o[~_bad].reset_index(drop=True)

    return o


def _load_members_and_lookup(data: dict, o: pd.DataFrame,
                              member_sheets, login_sheets: list) -> tuple:
    """회원 시트(자사몰+사업자몰) + 접속일 + 전화번호 로드 (미리 읽어둔 시트 dict 사용)"""
    if isinstance(member_sheets, str):
        member_sheets = [member_sheets]
    m = pd.concat([data.get(s, pd.DataFrame()) for s in member_sheets],
                  ignore_index=True).copy()
    # 두 시트에 다 있는 회원(같은 아이디)은 자사몰(등급 있음, 앞에 옴) 행만 남김
    _idc0 = gcol(m, '아이디')
    if _idc0 and len(m):
        m = m.drop_duplicates(subset=[_idc0], keep='first').reset_index(drop=True)

    idc   = gcol(m, '아이디')
    gc    = gcol(m, '회원등급', '등급')
    nc    = gcol(m, '이름', '성명')
    cntc  = gcol(m, '총 실주문건수', '총실주문건수', '기간내 주문건수')
    amtc  = gcol(m, '총 결제금액', '총결제금액')
    perc  = gcol(m, '12개월', '12개월구매', '12개월 구매')
    if not perc:
        perc = gcol(m, '기간내구매금액', '기간내 구매금액')
    상호c = gcol(m, '상호', '상호명', '업체명')
    업태c = gcol(m, '업태', '업종')
    가입c = gcol(m, '회원가입일', '가입일', '가입')

    ne = {v: '' for v in NONE_VALS}

    m['__id__']         = m[idc].astype(str).str.strip()    if idc  else ''
    m['__name__']       = m[nc].astype(str).str.strip()     if nc   else ''

    # 수령인으로 빈 이름 채우기 (이름이 nan/빈값인 회원)
    rec_lkp = (
        o[~o['__recipient__'].isin(NONE_VALS) & (o['__recipient__'] != '')]
        .drop_duplicates('__id__', keep='last')
        .set_index('__id__')['__recipient__']
        .to_dict()
    )
    def _fill_name(row):
        s = str(row['__name__']).strip()
        if s in NONE_VALS or s == '':
            return rec_lkp.get(str(row['__id__']).strip(), s)
        return s
    m['__name__'] = m.apply(_fill_name, axis=1)
    m['__grade_raw__']  = m[gc].astype(str).str.strip()     if gc   else '일반'
    m['__grade__']      = m['__grade_raw__'].apply(grade_label)
    m['__orders__']     = to_num(m[cntc])                   if cntc else 0
    m['__amount__']     = to_num(m[amtc])                   if amtc else 0
    m['__period_amt__'] = to_num(m[perc])                   if perc else 0
    m['__상호__']       = m[상호c].astype(str).str.strip().replace(ne) if 상호c else ''
    m['__업태__']       = m[업태c].astype(str).str.strip().replace(ne) if 업태c else ''
    m['__signup__']     = pd.to_datetime(m[가입c], errors='coerce')   if 가입c else pd.NaT

    # 상호 있으면 사업자로 재분류 (임직원 등급은 유지)
    def _fix_grade(row):
        if row['__grade__'] in ('임직원', '비회원'):
            return row['__grade__']
        sang = str(row['__상호__']).strip()
        if sang and sang not in NONE_VALS:
            return '사업자'
        return row['__grade__']
    m['__grade__'] = m.apply(_fix_grade, axis=1)

    # ── 비회원 합성 회원 rows 생성 ──────────────────────────────
    # 합성 비회원 행: '비회원_'로 재배정된 주문(진짜 게스트)만 대상 (회원은 위에서 제외됨)
    bm_o = o[o['__id__'].astype(str).str.startswith('비회원_')].copy() if '__id__' in o.columns else pd.DataFrame()
    if len(bm_o) > 0:
        phc_o = gcol(bm_o, '전화번호', '연락처')
        bm_grp = bm_o.groupby('__id__', as_index=False).agg(
            __name__     =('__recipient__', 'first'),
            __orders__   =('__order_no__', 'nunique'),
            __amount__   =('__pay__', 'sum'),
            __period_amt__=('__pay__', 'sum'),
        )
        if phc_o:
            ph_bm = (bm_o.dropna(subset=[phc_o])
                     .drop_duplicates('__id__')
                     .set_index('__id__')[phc_o].to_dict())
            bm_grp['__phone__'] = bm_grp['__id__'].map(ph_bm)
        bm_grp['__grade__']     = '비회원'
        bm_grp['__grade_raw__'] = '비회원'
        bm_grp['__상호__']       = ''
        bm_grp['__업태__']       = ''
        bm_grp['__last_login__'] = pd.NaT
        bm_grp['__signup__']     = pd.NaT
        m = pd.concat([m, bm_grp], ignore_index=True)

    employee_ids = set(m[m['__grade_raw__'].str.contains('임직원', na=False)]['__id__'])

    login_lookup = {}
    signup_lookup = {}
    for ls in login_sheets:
        try:
            ldf = data.get(ls, pd.DataFrame()).copy()
            lid  = gcol(ldf, '아이디')
            if not lid:
                continue
            ldf[lid]  = ldf[lid].astype(str).str.strip()
            lcol = next((c for c in ldf.columns if '최종접속일' in c), None)
            scol = next((c for c in ldf.columns if '가입' in c), None)
            if lcol:
                ldf[lcol] = pd.to_datetime(ldf[lcol], errors='coerce')
                lmax = ldf.dropna(subset=[lcol]).groupby(lid)[lcol].max()
                for xid, ts in lmax.items():
                    if xid not in login_lookup or ts > login_lookup[xid]:
                        login_lookup[xid] = ts
            if scol:
                ldf[scol] = pd.to_datetime(ldf[scol], errors='coerce')
                smin = ldf.dropna(subset=[scol]).groupby(lid)[scol].min()
                for xid, ts in smin.items():
                    if xid not in signup_lookup or ts < signup_lookup[xid]:
                        signup_lookup[xid] = ts
        except:
            pass

    m['__last_login__'] = m['__id__'].map(login_lookup)
    # 가입일: 회원 시트에서 직접 읽은 값 우선, 비면 lookup으로 채움
    if '__signup__' not in m.columns:
        m['__signup__'] = pd.NaT
    m['__signup__'] = m['__signup__'].fillna(m['__id__'].map(signup_lookup))

    phone_lookup = {}
    phc = gcol(o, '전화번호', '연락처')
    if phc and phc in o.columns:
        ph = o[['__id__', phc]].copy().rename(columns={phc: '_ph'})
        ph = ph[~ph['_ph'].astype(str).str.strip().isin(NONE_VALS)]
        phone_lookup = ph.drop_duplicates('__id__').set_index('__id__')['_ph'].to_dict()

    # ── 회원 연락처(__phone__) 채우기 ───────────────────────────
    # 1순위: 회원 시트 휴대폰번호 → 2순위: 주문 시트 전화번호(phone_lookup)
    # ⚠ pandas 함정: object 컬럼의 None/NaN은 .astype(str)로 문자열 'None'이
    #    되지 않고 float nan으로 남는다. 그러면 (nan != '') == True 라서 .where가
    #    "값 있음"으로 보고 다음 소스를 안 가져온다 → 전부 빈칸. 반드시 fillna('') 먼저.
    def _phser(s):
        return s.fillna('').astype(str).str.strip().replace(ne)
    if '__phone__' not in m.columns:
        m['__phone__'] = ''
    _cur = _phser(m['__phone__'])
    폰c = gcol(m, '휴대폰', '핸드폰', '휴대전화', '전화번호', '전화', '연락처')
    if 폰c and 폰c != '__phone__':
        _cur = _cur.where(_cur != '', _phser(m[폰c]))
    _cur = _cur.where(_cur != '', _phser(m['__id__'].map(phone_lookup)))
    m['__phone__'] = _cur.apply(_fmt_phone)

    return m, employee_ids, phone_lookup


def _unify_by_phone(o, m, emp_ids, phone_lkp):
    """전화번호가 같은 아이디를 한 명으로 통합한다.
    (카카오/네이버 연동 재가입, 한 사람이 만든 복수 아이디 → 같은 번호면 동일인)
    같은 번호 그룹의 대표 아이디(주문 많은 순)로 o/m 의 __id__ 를 remap."""
    def _dig(x):
        s = re.sub(r'[^0-9]', '', str(x))
        if len(s) == 10 and s.startswith('10'):   # 0 빠진 휴대폰 보정
            s = '0' + s
        return s
    # 아이디별 대표 전화: 회원 __phone__ 우선 → 주문 전화번호
    id_phone = {}
    if '__phone__' in m.columns:
        for i, p in zip(m['__id__'].astype(str), m['__phone__']):
            d = _dig(p)
            if len(d) >= 10 and i not in id_phone:
                id_phone[i] = d
    phc = gcol(o, '전화번호', '연락처')
    if phc:
        for i, p in zip(o['__id__'].astype(str), o[phc]):
            d = _dig(p)
            if len(d) >= 10 and i not in id_phone:
                id_phone[i] = d
    # 전화 → 아이디 집합
    phone_ids = {}
    for i, p in id_phone.items():
        phone_ids.setdefault(p, set()).add(i)
    # 대표 아이디 = 주문 많은 순(동률이면 사전순)
    order_cnt = o['__id__'].astype(str).value_counts().to_dict()
    id2canon = {}
    for p, ids in phone_ids.items():
        if len(ids) < 2:
            continue
        canon = sorted(ids, key=lambda x: (-order_cnt.get(x, 0), x))[0]
        for i in ids:
            if i != canon:
                id2canon[i] = canon
    if not id2canon:
        return o, m, emp_ids, phone_lkp
    def _rc(i):
        i = str(i)
        return id2canon.get(i, i)
    o = o.copy()
    o['__id__'] = o['__id__'].astype(str).map(_rc)
    emp_ids = set(_rc(e) for e in emp_ids)
    phone_lkp = {_rc(k): v for k, v in phone_lkp.items()}
    m = m.copy()
    m['__id__'] = m['__id__'].astype(str).map(_rc)
    m = _merge_member_dups(m)
    return o, m, emp_ids, phone_lkp


def _merge_member_dups(m):
    """remap 후 같은 __id__ 가 된 회원 행들을 한 행으로 병합."""
    if not m['__id__'].duplicated().any():
        return m
    GRADE_PRI = {'사업자': 0, '임직원': 1, '일반': 2, '비회원': 3}
    def _first_ok(s):
        for v in s:
            t = str(v).strip()
            if t and t not in NONE_VALS:
                return v
        return s.iloc[0]
    def _best_grade(s):
        vals = [v for v in s if str(v).strip() in GRADE_PRI]
        return min(vals, key=lambda g: GRADE_PRI[str(g).strip()]) if vals else _first_ok(s)
    aggs = {}
    for col in m.columns:
        if col == '__id__':
            continue
        if col == '__grade__':
            aggs[col] = _best_grade
        elif col == '__signup__':
            aggs[col] = 'min'
        elif col == '__last_login__':
            aggs[col] = 'max'
        elif col in ('__orders__', '__amount__', '__period_amt__'):
            aggs[col] = 'sum'
        else:
            aggs[col] = _first_ok
    return m.groupby('__id__', as_index=False, sort=False).agg(aggs)


def load_data_fast(path: str):
    """전체 로드 — 최초 1회 또는 캐시 없을 때. 워크북을 한 번만 열어 처리."""
    data, order_sheets, member_sheets, login_sheets = _read_workbook(path)
    member_ids = _collect_member_ids(data, member_sheets)
    o, row_counts = _read_orders(data, order_sheets, member_ids)
    m, emp_ids, phone_lkp = _load_members_and_lookup(data, o, member_sheets, login_sheets)
    o, m, emp_ids, phone_lkp = _unify_by_phone(o, m, emp_ids, phone_lkp)
    return o, m, emp_ids, phone_lkp, row_counts


def load_data_incremental(path: str, cached_o: pd.DataFrame, cached_row_count):
    """주문 시트가 여러 개(고정분+신규분)라 전체 재집계가 안전.
    주문 시트는 행수가 적어 부담이 거의 없음."""
    return load_data_fast(path)


# ═══════════════════════════════════════════════════════════════
# 캐시 관리
# ═══════════════════════════════════════════════════════════════
def _file_sig(path: str):
    """파일 식별자: (mtime, fsize) 조합 — 내용 변경 없는 저장은 캐시 재사용"""
    s = os.stat(path)
    return (s.st_mtime, s.st_size)

def get_data(path: str):
    try:
        sig = _file_sig(path)
    except FileNotFoundError:
        return None, None, None, None, f"파일 없음: {path}"

    # ① 세션 메모리 캐시 (sig 일치 → 즉각 반환)
    if (st.session_state.get('data_path') == path and
            st.session_state.get('data_sig') == sig):
        return (st.session_state['o'], st.session_state['m'],
                st.session_state['emp_ids'], st.session_state['phone_lkp'], None)

    # ② pkl 파일 캐시 로드 시도
    cp = Path(path).with_suffix('.cache.pkl')
    cached = None
    if cp.exists():
        try:
            with open(cp, 'rb') as f:
                cached = pickle.load(f)
        except:
            cached = None

    # 스키마 버전 불일치 캐시는 무효 처리 (컬럼 추가 등 코드 변경 반영)
    if cached and cached.get('schema') != CACHE_SCHEMA:
        cached = None

    # ③ pkl sig 일치 → 바로 사용 (엑셀 열 필요 없음)
    if cached and cached.get('sig') == sig:
        _save_ss(path, sig, cached['o'], cached['m'],
                 cached['emp_ids'], cached['phone_lkp'])
        return cached['o'], cached['m'], cached['emp_ids'], cached['phone_lkp'], None

    # ④ 파일이 변경됨 → 증분 or 전체 로드
    try:
        if cached and 'order_raw_rows' in cached and cached.get('o') is not None:
            with st.spinner("📊 새 주문 반영 중..."):
                o, m, emp_ids, phone_lkp, new_rows = load_data_incremental(
                    path, cached['o'], cached['order_raw_rows'])
        else:
            with st.spinner("📊 데이터 읽는 중... (최초 1회)"):
                o, m, emp_ids, phone_lkp, new_rows = load_data_fast(path)

        try:
            with open(cp, 'wb') as f:
                pickle.dump({'sig': sig, 'schema': CACHE_SCHEMA, 'o': o, 'm': m,
                             'emp_ids': emp_ids, 'phone_lkp': phone_lkp,
                             'order_raw_rows': new_rows}, f)
        except:
            pass

        _save_ss(path, sig, o, m, emp_ids, phone_lkp)
        return o, m, emp_ids, phone_lkp, None

    except Exception as e:
        import traceback
        return None, None, None, None, traceback.format_exc()

def _save_ss(path, sig, o, m, emp_ids, phone_lkp):
    st.session_state.update(data_path=path, data_sig=sig,
                            o=o, m=m, emp_ids=emp_ids, phone_lkp=phone_lkp)
    for k in ('order_stats', 'today_ids'):
        st.session_state.pop(k, None)


# ═══════════════════════════════════════════════════════════════
# 주문 통계 (최근 + 직전 동시 계산)
# ═══════════════════════════════════════════════════════════════
def get_order_stats(o: pd.DataFrame) -> pd.DataFrame:
    if 'order_stats' not in st.session_state:
        agg = (
            o.groupby(['__id__', '__order_no__', '__date__'], dropna=False)
             .agg(금액=('__pay__', 'sum'),
                  품목=('__item__',
                         lambda x: ' / '.join(x.dropna().astype(str).unique())))
             .reset_index()
             .sort_values(['__id__', '__date__'])
        )

        # ── 최근 주문 ──────────────────────────────────────────
        latest = (
            agg.groupby('__id__').last()
            [['__date__', '금액', '품목']]
            .rename(columns={'__date__': '최근주문일', '금액': '최근주문금액', '품목': '최근주문품목'})
        )
        # ── 직전 주문 ──────────────────────────────────────────
        prev = (
            agg.groupby('__id__').nth(-2).reset_index()
            [['__id__', '__date__', '금액', '품목']]
            .rename(columns={'__date__': '직전주문일', '금액': '직전주문금액', '품목': '직전주문품목'})
            .set_index('__id__')
        )
        # ── 누적 통계 ──────────────────────────────────────────
        cumul = agg.groupby('__id__').agg(
            누적결제=('금액', 'sum'),
            총주문수=('__order_no__', 'nunique'),
        )
        # ── 12개월 구매 (REPORT_START 이후) ───────────────────
        twelve = (
            agg[agg['__date__'] >= REPORT_START]
            .groupby('__id__')['금액'].sum()
            .rename('12개월구매')
        )
        # ── 구매주기 (평균 주문 간격) ──────────────────────────
        def avg_cycle(dates):
            d = sorted(set(dates.dropna().tolist()))
            if len(d) < 2:
                return None
            diffs = [(d[i+1] - d[i]).days for i in range(len(d)-1)]
            return round(sum(diffs) / len(diffs))

        cycles = (
            agg.groupby('__id__')['__date__']
            .apply(avg_cycle)
            .rename('구매주기_일')
        )
        # ── 이탈위험 ───────────────────────────────────────────
        today     = pd.Timestamp.today().normalize()
        last_date = agg.groupby('__id__')['__date__'].max()
        days_since = (today - last_date).dt.days.rename('경과일')

        stats = latest.join(prev, how='left')
        stats = stats.join(cumul,     how='left')
        stats = stats.join(twelve,    how='left')
        stats = stats.join(cycles,    how='left')
        stats = stats.join(days_since, how='left')

        def risk_label(row):
            days  = row.get('경과일')
            cycle = row.get('구매주기_일')
            if days is None or (isinstance(days, float) and pd.isna(days)):
                return '-'
            try:
                days = int(days)
            except:
                return '-'
            if cycle and not pd.isna(cycle) and int(cycle) > 0:
                # 통일 기준: 마지막 주문이 평균 구매주기를 초과(ratio>1.0)하면 이탈 위기
                ratio = days / int(cycle)
                if ratio > 1.0: return '이탈위험'
                else:           return '양호'
            else:
                if days > 90:  return '재구매필요'
                else:          return '신규'

        stats['이탈위험'] = stats.apply(risk_label, axis=1)
        st.session_state['order_stats'] = stats
    return st.session_state['order_stats']


# ═══════════════════════════════════════════════════════════════
# RFM 회원 세분화
# ═══════════════════════════════════════════════════════════════
RFM_M_HIGH = 200000        # 고액 기준 (실결제 누적, 원)
RFM_GROUPS = ['VIP', '충성', '신규', '잠재이탈', '휴면', '미구매']
RFM_GROUP_META = {
    'VIP':      ('🏆 VIP',      '#7B2FBE', '최근 6개월 내 구매 · 4회 이상 또는 누적 20만원↑'),
    '충성':     ('💚 충성',     '#2E7D32', '최근 6개월 내 2~3회 반복 구매'),
    '신규':     ('🌱 신규',     '#1565C0', '최근 6개월 내 1회 구매 (유입 초기)'),
    '잠재이탈': ('⚠️ 잠재이탈', '#EF6C00', '마지막 구매가 6~12개월 전 (관리 필요)'),
    '휴면':     ('😴 휴면',     '#757575', '12개월 넘게 구매 없음 (재활성 대상)'),
    '미구매':   ('⬜ 미구매',   '#90A4AE', '가입했으나 구매 이력 없음'),
}

def build_rfm(o, o_stats, m, emp_ids):
    """회원별 RFM 그룹 분류. 1명=1그룹 (상위 그룹 우선), 임직원 제외."""
    base = (m[['__id__', '__name__', '__grade__', '__상호__']]
            .drop_duplicates('__id__').copy())
    base['__id__'] = base['__id__'].astype(str)
    emp = set(str(e) for e in emp_ids)
    base = base[~base['__id__'].isin(emp)].reset_index(drop=True)

    s = o_stats.copy()
    s.index = s.index.astype(str)
    base['F']      = base['__id__'].map(s['총주문수']).fillna(0).astype(int)
    base['M']      = base['__id__'].map(s['누적결제']).fillna(0)
    base['R일']    = base['__id__'].map(s['경과일'])
    base['최근주문일'] = base['__id__'].map(s['최근주문일'])
    base['객단가'] = (base['M'] / base['F'].where(base['F'] > 0)).fillna(0)

    def assign(row):
        f, mny, rd = row['F'], row['M'], row['R일']
        if f <= 0 or pd.isna(rd):
            return '미구매'
        months = rd / 30.44
        if months > 12: return '휴면'
        if months > 6:  return '잠재이탈'
        if f >= 4 or mny >= RFM_M_HIGH: return 'VIP'
        if f >= 2:      return '충성'
        return '신규'
    base['그룹'] = base.apply(assign, axis=1)

    # 할인 민감도: 쿠폰/적립금 사용 주문 비율 (데이터 있을 때만)
    if '__coupon__' in o.columns:
        oc = o[['__id__', '__order_no__', '__coupon__']].copy()
        oc['__id__'] = oc['__id__'].astype(str)
        od = oc.groupby(['__id__', '__order_no__'])['__coupon__'].sum().reset_index()
        od['used'] = od['__coupon__'] > 0
        cs = od.groupby('__id__')['used'].mean() * 100
        base['할인율'] = base['__id__'].map(cs).fillna(0)
    else:
        base['할인율'] = float('nan')
    return base


def get_today_ids(o: pd.DataFrame) -> set:
    """전날 00:00 이후 주문자 (아침에 전날+당일 오전 주문 업데이트 기준)"""
    if 'today_ids' not in st.session_state:
        cutoff = pd.Timestamp.today().normalize() - pd.Timedelta(days=1)
        st.session_state['today_ids'] = set(
            o[o['__date__'] >= cutoff]['__id__'].astype(str).unique()
        )
    return st.session_state['today_ids']


# ═══════════════════════════════════════════════════════════════
# 이번주 주문 테이블
# ═══════════════════════════════════════════════════════════════
def build_weekly_table(o, m, o_stats, emp_ids):
    """최근 7일 주문건별 목록 — 같은 고객이 여러 번 주문하면 여러 행으로 표시"""
    weekly_cut = pd.Timestamp.today().normalize() - pd.Timedelta(days=7)
    weekly_o   = o[
        (o['__date__'] >= weekly_cut) &
        (~o['__id__'].astype(str).isin(emp_ids))
    ]

    # 주문번호별 집계
    order_agg = (
        weekly_o.groupby(['__id__', '__order_no__', '__date__'], dropna=False)
        .agg(금액=('__pay__', 'sum'),
             품목=('__item__', lambda x: ' / '.join(x.dropna().astype(str).unique())))
        .reset_index()
        .sort_values('__date__', ascending=False)
    )

    m_idx = m.set_index('__id__') if '__id__' in m.columns else m
    rows = []
    for _, row in order_agg.iterrows():
        mid  = str(row['__id__'])
        mem  = m_idx.loc[mid] if mid in m_idx.index else None
        stat = o_stats.loc[mid] if mid in o_stats.index else None

        name  = clean_str(mem['__name__'])        if mem  is not None else mid
        grade = clean_str(mem['__grade__'])       if mem  is not None else '-'
        sang  = clean_str(mem.get('__상호__','-')) if mem  is not None else '-'
        upte  = clean_str(mem.get('__업태__','-')) if mem  is not None else '-'

        cycle = stat.get('구매주기_일') if stat is not None and hasattr(stat,'get') else None
        risk  = stat.get('이탈위험','-') if stat is not None and hasattr(stat,'get') else '-'
        cumul = int(stat.get('누적결제', 0) or 0) if stat is not None and hasattr(stat,'get') else 0
        cycle_str = f"약 {int(cycle)}일" if cycle and not pd.isna(cycle) else '-'

        rows.append({
            '_id':    mid,
            '이름':   name,
            '등급':   grade,
            '상호':   sang,
            '업태':   upte,
            '주문일': fmt_d(row['__date__']),
            '주문금액': int(row['금액']),
            '주문품목': clean_str(row['품목']),
            '구매주기': cycle_str,
            '이탈위험': RISK_EMOJI.get(risk, risk),
            '누적결제': cumul,
        })

    return pd.DataFrame(rows) if rows else pd.DataFrame()


# ═══════════════════════════════════════════════════════════════
# 메인 테이블
# ═══════════════════════════════════════════════════════════════
def build_table(m, o_stats, today_ids, phone_lkp, emp_ids, grade_filter):
    df = m.copy()
    df['__id__'] = df['__id__'].astype(str)

    if grade_filter:  # 선택된 항목 있을 때만 필터
        df = df[df['__grade__'].isin(grade_filter)]

    df = df.join(o_stats, on='__id__', how='left')
    df['_today'] = df['__id__'].isin(today_ids)

    # 정렬: 오늘 주문자 상단 → 누적결제 내림차순
    sort_val = df['누적결제'] if '누적결제' in df else df.get('__period_amt__', 0)
    df = df.assign(_sort_val=pd.to_numeric(sort_val, errors='coerce').fillna(0))
    df = df.sort_values(['_today', '_sort_val'], ascending=[False, False]).reset_index(drop=True)

    def _fd(col):
        s = col.astype(str).str.strip()
        return s.where(~s.isin(NONE_VALS), '-').str[:10]

    def _fm(col):
        n = pd.to_numeric(col, errors='coerce').fillna(0).astype(int)
        return n.apply(lambda v: f'{v:,}원' if v > 0 else '-')

    def _ds(col):
        s = col.astype(str).str.strip()
        return s.where(~s.isin(NONE_VALS), '-')

    def _cycle(col):
        return col.apply(lambda v:
            f'{int(v)}일' if pd.notna(v) and str(v) not in NONE_VALS and int(float(v)) > 0
            else '-')

    empty = pd.Series('-', index=df.index)

    display = pd.DataFrame({
        '':             df['_today'].map({True: '🔴', False: ''}),
        '이름':          _ds(df['__name__']),
        '등급':          _ds(df['__grade__']),
        '상호':          _ds(df['__상호__']),
        '업태':          _ds(df['__업태__']),
        '가입일':        _fd(df['__signup__']) if '__signup__' in df else empty,
        '최종접속일':    _fd(df['__last_login__']),
        '최근주문일':    _fd(df['최근주문일'])    if '최근주문일'    in df else empty,
        '최근주문금액':  _fm(df['최근주문금액'])  if '최근주문금액'  in df else empty,
        '최근주문품목':  _ds(df['최근주문품목'])  if '최근주문품목'  in df else empty,
        '직전주문일':    _fd(df['직전주문일'])    if '직전주문일'    in df else empty,
        '직전주문금액':  _fm(df['직전주문금액'])  if '직전주문금액'  in df else empty,
        '직전주문품목':  _ds(df['직전주문품목'])  if '직전주문품목'  in df else empty,
        '구매주기':      _cycle(df['구매주기_일']) if '구매주기_일'  in df else empty,
        '이탈위험':      df['이탈위험'].apply(lambda v: RISK_EMOJI.get(str(v), str(v))) if '이탈위험' in df else empty,
        '12개월 구매(원)': pd.to_numeric(df.get('12개월구매', df.get('__period_amt__', 0)),
                                        errors='coerce').fillna(0).astype(int),
        '누적결제(원)':    pd.to_numeric(df.get('누적결제',    df.get('__amount__',    0)),
                                        errors='coerce').fillna(0).astype(int),
        '_id':           df['__id__'],
    })
    return display, df


# ═══════════════════════════════════════════════════════════════
# 고객 상세 (2열 비교 레이아웃)
# ═══════════════════════════════════════════════════════════════
def show_detail(o, member_row, o_stats, phone_lkp):
    try:
        mid   = str(member_row['__id__'])
        name  = str(member_row['__name__'])
        grade = str(member_row['__grade__'])
        color = GRADE_COLOR.get(grade, '#555')

        st.markdown(
            f"<h3 style='margin-bottom:4px'>{name} "
            f"<span style='background:{color};color:white;padding:3px 10px;"
            f"border-radius:12px;font-size:0.75em'>{grade}</span></h3>",
            unsafe_allow_html=True
        )

        # ── 주문 통계 (주문 데이터에서 직접 계산) ─────────────
        cust_o = o[o['__id__'].astype(str) == mid]
        total_orders = int(cust_o['__order_no__'].nunique())
        total_amt    = int(cust_o['__pay__'].sum())
        twelve_amt   = int(cust_o[cust_o['__date__'] >= REPORT_START]['__pay__'].sum())

        # ── 기본 정보 (3열 × 2행, 정렬 균일) ──────────────────
        c1, c2, c3 = st.columns(3)
        c1.metric("아이디",    mid)
        c1.metric("전화번호",  phone_lkp.get(mid, '-'))
        c2.metric("상호",      clean_str(member_row.get('__상호__', '-')))
        c2.metric("업태",      clean_str(member_row.get('__업태__', '-')))
        c3.metric("가입일",     fmt_d(member_row.get('__signup__', '')))
        c3.metric("최종접속일",  fmt_d(member_row.get('__last_login__', '')))

        stats_row = o_stats.loc[mid] if mid in o_stats.index else {}
        cycle_val = stats_row.get('구매주기_일', None) if hasattr(stats_row, 'get') else None
        risk_val  = stats_row.get('이탈위험', '-')     if hasattr(stats_row, 'get') else '-'
        cycle_str = f"약 {int(cycle_val)}일" if cycle_val and not pd.isna(cycle_val) else '-'

        # ── 구매 지표 (3열) ────────────────────────────────────
        p1, p2, p3 = st.columns(3)
        p1.metric("누적 결제",   fmt_m(total_amt))
        p2.metric("총 주문수",   f"{total_orders}건")
        p3.metric("12개월 구매", fmt_m(twelve_amt))

        # ── 구매주기 / 이탈위험 ────────────────────────────────
        RISK_COLOR = {
            '양호': '#22c55e', '주의': '#f59e0b',
            '이탈위험': '#ef4444', '재구매필요': '#f97316',
            '신규': '#94a3b8', '-': '#94a3b8',
        }
        rc = RISK_COLOR.get(risk_val, '#94a3b8')
        st.divider()
        st.markdown(
            f"<div style='display:flex;gap:40px;padding:16px 24px;"
            f"background:#f8fafc;border:1.5px solid #e2e8f0;border-radius:12px;"
            f"margin:4px 0 8px'>"
            f"<div><div style='font-size:0.78rem;color:#888;margin-bottom:4px'>구매주기</div>"
            f"<div style='font-size:1.4rem;font-weight:700'>{cycle_str}</div></div>"
            f"<div style='width:1px;background:#e2e8f0;margin:0 4px'></div>"
            f"<div><div style='font-size:0.78rem;color:#888;margin-bottom:4px'>이탈위험</div>"
            f"<div style='font-size:1.4rem;font-weight:700;color:{rc}'>{risk_val}</div></div>"
            f"</div>",
            unsafe_allow_html=True
        )

        # ── 최근 vs 직전 주문 비교 (2열) ─────────────────────
        st.divider()
        col_a, col_b = st.columns(2)

        with col_a:
            with st.container(border=True):
                st.markdown(
                    "<p style='font-size:1rem;font-weight:700;color:#1565C0;"
                    "margin-bottom:8px'>최근 주문</p>",
                    unsafe_allow_html=True)
                if mid in o_stats.index:
                    r = o_stats.loc[mid]
                    st.metric("주문일",   fmt_d(r.get('최근주문일', '')))
                    st.metric("결제금액", fmt_m(r.get('최근주문금액', 0)))
                    st.markdown(f"**주문품목**\n\n{clean_str(r.get('최근주문품목', '-'))}")
                else:
                    st.caption("주문 없음")

        with col_b:
            with st.container(border=True):
                st.markdown(
                    "<p style='font-size:1rem;font-weight:700;color:#888;"
                    "margin-bottom:8px'>직전 주문</p>",
                    unsafe_allow_html=True)
                if mid in o_stats.index:
                    r = o_stats.loc[mid]
                    d_val = r.get('직전주문일', None)
                    a_val = r.get('직전주문금액', None)
                    p_val = r.get('직전주문품목', None)
                    if pd.notna(d_val) and str(d_val) not in NONE_VALS:
                        st.metric("주문일",   fmt_d(d_val))
                        st.metric("결제금액", fmt_m(a_val))
                        st.markdown(f"**주문품목**\n\n{clean_str(p_val or '-')}")
                    else:
                        st.caption("직전 주문 없음 (첫 주문)")
                else:
                    st.caption("주문 없음")

        # ── 월별 구매금액 그래프 ──────────────────────────────────
        st.divider()
        if len(cust_o):
            cut_12m = (pd.Timestamp.today().normalize() - pd.DateOffset(months=12)).to_period('M').strftime('%Y-%m')
            monthly = (
                cust_o.assign(__month__=cust_o['__date__'].dt.to_period('M').astype(str))
                .groupby('__month__', as_index=False)
                .agg(결제금액=('__pay__', 'sum'))
                .sort_values('__month__')
            )
            monthly = monthly[monthly['__month__'] >= cut_12m]
            fig_m = px.line(
                monthly, x='__month__', y='결제금액',
                labels={'__month__': '', '결제금액': '결제금액(원)'},
                color_discrete_sequence=['#7B2FBE'],
                height=300,
                markers=True,
                title='월별 구매금액',
            )
            fig_m.update_layout(
                margin=dict(l=0, r=0, t=40, b=0),
                plot_bgcolor='white', paper_bgcolor='white',
                title_font=dict(size=14, color='#444'),
                xaxis=dict(type='category', showgrid=False, title=''),
                yaxis=dict(title='', gridcolor='#f0f0f0', tickformat=','),
            )
            fig_m.update_traces(
                hovertemplate='%{x}<br>%{y:,}원<extra></extra>',
                line=dict(width=2.5),
                marker=dict(size=7),
            )
            st.plotly_chart(fig_m, width='stretch')

        # ── 전체 히스토리 ──────────────────────────────────────
        st.divider()
        st.markdown("#### 🧾 전체 주문 히스토리")
        if len(cust_o):
            hist = (
                cust_o
                .groupby(['__order_no__', '__date__'], dropna=False)
                .agg(금액=('__pay__', 'sum'),
                     품목=('__item__',
                           lambda x: ' / '.join(x.dropna().astype(str).unique())))
                .reset_index()
                .sort_values('__date__', ascending=False)
            )
            hist['주문일']   = hist['__date__'].apply(fmt_d)
            hist['결제금액'] = hist['금액'].apply(fmt_m)
            st.dataframe(
                hist[['주문일', '결제금액', '품목']],
                width='stretch', hide_index=True,
                height=min(420, 45 + 36 * len(hist)),
            )
        else:
            st.info("주문 내역 없음")

    except Exception as e:
        import traceback
        st.error(f"상세 정보 표시 오류: {e}")
        st.code(traceback.format_exc())


# ═══════════════════════════════════════════════════════════════
# 페이지 본문 (사이드바 페이지에서 호출) — 세션의 o/m 사용
# ═══════════════════════════════════════════════════════════════
@st.cache_data(show_spinner=False)
def _prod_cat_rank():
    """기준표 '분류' 기반 상품 정렬 순위: {대표명: (분류순서, 기준표행)}."""
    CAT_ORDER = ['스틱', '원액', '액상', '원두', '선물세트', '과채', '굿즈',
                 '사업자 이용권', '서포터즈']
    rank = {}
    base = Path(__file__).parent / '기준표.xlsx'
    if base.exists():
        try:
            df = pd.read_excel(base, dtype=str)
            repc = gcol(df, '대표명', '대표')
            catc = gcol(df, '분류')
            for i, r in df.iterrows():
                name = str(r[repc]).strip() if repc else ''
                cat = str(r[catc]).strip() if catc else ''
                if name and name not in rank:
                    ci = CAT_ORDER.index(cat) if cat in CAT_ORDER else len(CAT_ORDER)
                    rank[name] = (ci, int(i))
        except Exception:
            pass
    return rank


def render_product_analysis():
    """상품 분석 본문 (판매 현황 + 재구매율)."""
    o = st.session_state['o']
    m = st.session_state['m']
    emp_ids = st.session_state.get('emp_ids', set())
    phone_lkp = st.session_state.get('phone_lkp', {})

    # 채널 선택 (자사몰 / 사업자몰) — 선택한 몰의 주문만으로 집계
    if '__channel__' in o.columns:
        ch = st.radio("🏬 채널", ["전체", "자사몰", "사업자몰"], horizontal=True,
                      key="prod_channel",
                      help="선택한 몰의 주문만으로 판매량·매출·재구매율을 계산합니다.")
        if ch != "전체":
            o = o[o['__channel__'] == ch]

    prod_sales, prod_conv = st.tabs(["📦 판매 현황", "🛒 재구매율"])

    with prod_sales:
        st.subheader("📦 상품별 판매 현황")

        period_opt  = st.radio("기간", ["전체", "최근 3개월", "최근 1개월", "최근 2주"], horizontal=True, key="prod_period")
        qty_rev_opt = st.radio("기준", ["수량(개)", "매출(원)"], horizontal=True, key="prod_metric")

        o_filt = o.copy()
        today_ts = pd.Timestamp.today().normalize()
        if period_opt == "최근 3개월":
            o_filt = o_filt[o_filt['__date__'] >= today_ts - pd.DateOffset(months=3)]
        elif period_opt == "최근 1개월":
            o_filt = o_filt[o_filt['__date__'] >= today_ts - pd.DateOffset(months=1)]
        elif period_opt == "최근 2주":
            o_filt = o_filt[o_filt['__date__'] >= today_ts - pd.Timedelta(weeks=2)]

        o_filt = o_filt[~o_filt['__id__'].isin(emp_ids)]

        if qty_rev_opt == "수량(개)":
            prod_agg = (
                o_filt.groupby('__product__', as_index=False)['__qty__'].sum()
                .rename(columns={'__qty__': '값', '__product__': '상품'})
                .sort_values('값', ascending=False)
                .head(10)
                .sort_values('값')
            )
            prod_agg['값'] = prod_agg['값'].round(0).astype(int)
            x_label   = '판매수량(개)'
            hover_fmt = '%{x:,}개'
        else:
            prod_agg = (
                o_filt.groupby('__product__', as_index=False)['__pay__'].sum()
                .rename(columns={'__pay__': '값', '__product__': '상품'})
                .sort_values('값', ascending=False)
                .head(10)
                .sort_values('값')
            )
            prod_agg['값'] = prod_agg['값'].round(0).astype(int)
            x_label   = '매출(원)'
            hover_fmt = '%{x:,}원'

        if prod_agg.empty:
            st.info("데이터 없음")
        else:
            fig_p = px.bar(
                prod_agg, x='값', y='상품',
                orientation='h',
                labels={'값': x_label, '상품': ''},
                color_discrete_sequence=['#1565C0'],
                height=max(320, len(prod_agg) * 44),
                text='값',
            )
            fig_p.update_layout(
                margin=dict(l=0, r=40, t=16, b=0),
                plot_bgcolor='white', paper_bgcolor='white',
                xaxis=dict(title='', showgrid=True, gridcolor='#f0f0f0'),
                yaxis=dict(title=''),
                bargap=0.3,
            )
            if qty_rev_opt == "수량(개)":
                fig_p.update_traces(
                    texttemplate='%{x:,}개', textposition='outside',
                    hovertemplate='%{y}<br>' + hover_fmt + '<extra></extra>'
                )
            else:
                fig_p.update_traces(
                    texttemplate='%{x:,}원', textposition='outside',
                    hovertemplate='%{y}<br>' + hover_fmt + '<extra></extra>'
                )
            st.plotly_chart(fig_p, width='stretch')

        # ── 상품별 판매 추이 (최근 1년) + 평균선 + 프로모션 표시 ──
        st.divider()
        st.markdown("**📈 상품별 판매 추이** (최근 1년 · 평균선 · 프로모션 표시)")
        o_all = o[~o['__id__'].isin(emp_ids)]
        prod_options = (o_all.groupby('__product__')['__qty__'].sum()
                        .sort_values(ascending=False).index.tolist())
        _crank = _prod_cat_rank()                       # 분류별로 정렬 (스틱·원액·원두끼리)
        prod_options = sorted(prod_options,
                              key=lambda p: (_crank.get(p, (99, 99999))[0],
                                             _crank.get(p, (99, 99999))[1], p))
        if prod_options:
            sel_prod = st.selectbox("추이를 볼 상품 선택", prod_options, key="prod_trend_sel")
            metric_col = '__qty__' if qty_rev_opt == "수량(개)" else '__pay__'
            y_title    = '판매수량(개)' if qty_rev_opt == "수량(개)" else '매출(원)'
            unit       = '개' if qty_rev_opt == "수량(개)" else '원'
            pdata = o_all[o_all['__product__'] == sel_prod].dropna(subset=['__date__']).copy()
            trend = (pdata.assign(_m=pdata['__date__'].dt.to_period('M').dt.to_timestamp())
                     .groupby('_m', as_index=False)[metric_col].sum()
                     .sort_values('_m'))
            if trend.empty:
                st.info("해당 상품의 판매 데이터가 없습니다.")
            else:
                # 최근 12개월만
                _cut = trend['_m'].max() - pd.DateOffset(months=11)
                trend = trend[trend['_m'] >= _cut].reset_index(drop=True)
                trend['값'] = trend[metric_col].round(0).astype(int)
                # 마지막 달이 '집계 중'(월 마감 전)이면 평균에서 제외
                import calendar as _cal
                _dmax = pd.Timestamp(o['__date__'].max())
                _partial_m = (_dmax.to_period('M').to_timestamp()
                              if _dmax.day < _cal.monthrange(_dmax.year, _dmax.month)[1] else None)
                _done = trend[trend['_m'] != _partial_m] if _partial_m is not None else trend
                _avg = (_done['값'].mean() if len(_done) else trend['값'].mean())
                trend['_mc'] = trend['_m'] + pd.Timedelta(days=15)   # 점을 '월 중앙'에 (음영 한가운데 오도록)
                _xr0 = trend['_m'].min()
                _xr1 = trend['_m'].max() + pd.DateOffset(months=1)
                fig_t = px.line(
                    trend, x='_mc', y='값', markers=True,
                    labels={'_mc': '', '값': y_title},
                    color_discrete_sequence=['#7B2FBE'], height=330,
                )
                fig_t.update_layout(
                    margin=dict(l=0, r=10, t=40, b=0),
                    plot_bgcolor='white', paper_bgcolor='white',
                    title=dict(text=f"{sel_prod} — 월별 {y_title}", font=dict(size=14, color='#444')),
                    xaxis=dict(showgrid=False, title='', dtick="M1", tickformat="%y-%m", range=[_xr0, _xr1]),
                    yaxis=dict(title='', gridcolor='#f0f0f0', tickformat=','),
                )
                fig_t.update_traces(line=dict(width=2.5), marker=dict(size=7),
                                    hovertemplate='%{x|%Y-%m}<br>%{y:,}' + unit + '<extra></extra>')
                # 평균선 (점선)
                fig_t.add_hline(y=_avg, line_dash="dash", line_color="#f59e0b", line_width=1.5,
                                annotation_text=f"평균 {_avg:,.0f}{unit}", annotation_position="top right",
                                annotation_font=dict(size=11, color="#b45309"))
                # 프로모션이 있던 '달 전체'를 음영 (월별 집계라 그 달 컬럼을 통째로 → 점이 음영 한가운데)
                import json as _json
                _pf = Path(__file__).parent / "promotions.json"
                _promos = []
                if _pf.exists():
                    try:
                        _promos = _json.loads(_pf.read_text(encoding='utf-8'))
                    except Exception:
                        _promos = []
                _cur_ch = st.session_state.get('prod_channel', '전체')
                for _pm in _promos:
                    try:
                        _ps = pd.Timestamp(_pm['start']); _pe = pd.Timestamp(_pm['end'])
                    except Exception:
                        continue
                    _m0 = _ps.to_period('M').to_timestamp()
                    _m1 = _pe.to_period('M').to_timestamp() + pd.DateOffset(months=1)
                    if _m1 <= _xr0 or _m0 >= _xr1:
                        continue
                    _pch = _pm.get('channel')
                    if _cur_ch != "전체" and _pch and _pch != _cur_ch:
                        continue
                    _disc = any(d.get('product') == sel_prod for d in _pm.get('discount_products', []))
                    _col = "#7B2FBE" if _disc else "#94a3b8"
                    _lbl = ("🏷️ " if _disc else "") + _pm.get('name', '')
                    fig_t.add_vrect(x0=max(_m0, _xr0), x1=min(_m1, _xr1),
                                    fillcolor=_col, opacity=0.16, line_width=0,
                                    annotation_text=_lbl, annotation_position="top left",
                                    annotation_font=dict(size=10, color=_col))
                st.plotly_chart(fig_t, width='stretch')
                st.caption("🟠 점선 = 월평균  ·  음영 = 프로모션이 있던 '달 전체' (🏷️ 보라색 = 이 상품 할인 포함)")

                # ── 💡 추이 자동 분석 (증감 원인) ───────────────────
                _pmd = pdata.assign(_m=pdata['__date__'].dt.to_period('M').dt.to_timestamp())
                _pmd = _pmd[_pmd['_m'] >= _cut]
                _mm2 = m.drop_duplicates('__id__')

                def _lab_of(r):
                    co = str(r.get('__상호__', '') or '').strip()
                    nm = str(r.get('__name__', '') or '').strip()
                    v = co if co and co.lower() not in ('nan', 'none') else nm
                    return v if v and v.lower() not in ('nan', 'none') else ''
                _id2nm = {str(r['__id__']): _lab_of(r) for _, r in _mm2.iterrows()}

                def _cn(cid):
                    v = _id2nm.get(str(cid), '')
                    return v if v else f"고객({cid})"
                _cust_m = _pmd.groupby(['_m', '__id__'], as_index=False)[metric_col].sum()

                def _promos_in(mts):
                    out = []
                    for _p in _promos:
                        try:
                            _s = pd.Timestamp(_p['start']); _e = pd.Timestamp(_p['end'])
                        except Exception:
                            continue
                        if _s < mts + pd.DateOffset(months=1) and _e >= mts:
                            if _cur_ch == "전체" or not _p.get('channel') or _p.get('channel') == _cur_ch:
                                _d = any(d.get('product') == sel_prod for d in _p.get('discount_products', []))
                                out.append((_p.get('name', ''), _d))
                    return out

                def _bigcust(mts, total):
                    sub = _cust_m[_cust_m['_m'] == mts]
                    if not len(sub) or not total:
                        return None
                    top = sub.sort_values(metric_col, ascending=False).iloc[0]
                    if top[metric_col] / total >= 0.4 and top[metric_col] >= 10:
                        return (_cn(top['__id__']), int(round(top[metric_col])))
                    return None

                _mser = trend.set_index('_m')['값']
                _dser = _done.set_index('_m')['값']
                def _ml(ts): return pd.Timestamp(ts).strftime('%Y-%m')
                # 단골(완료월 중 절반 이상 구매한 곳) + 평소 월별 구매처 수
                _cnt = _cust_m.groupby('__id__')['_m'].nunique()
                _reg_set = set(_cnt[_cnt >= max(2, len(_dser) // 2)].index.astype(str))
                _mc_cust = _cust_m[_cust_m['_m'].isin(list(_dser.index))].groupby('_m')['__id__'].nunique()
                _avg_cust = _mc_cust.mean() if len(_mc_cust) else 0
                _has_bigorders = any(_bigcust(mt, int(_dser.loc[mt])) for mt in _dser.index)
                _has_promo_month = any(_promos_in(mt) for mt in _dser.index)

                def _why_month(mts, val):
                    """그 달이 평균보다 높/낮은 이유를 추론."""
                    bits = []
                    above = val >= _avg
                    pr = _promos_in(mts)
                    sub = _cust_m[_cust_m['_m'] == mts]
                    ncust = sub['__id__'].nunique()
                    if above:
                        for nm, d in pr:
                            bits.append(f"🎁 '{nm}' 프로모션" + ("(이 상품 할인)" if d else ""))
                        bc = _bigcust(mts, val)
                        if bc:
                            bits.append(f"🏢 {bc[0]} 대량주문 {bc[1]:,}{unit}")
                        elif _avg_cust and ncust >= _avg_cust * 1.3:
                            bits.append(f"👥 구매처 {ncust}곳 (평소 {_avg_cust:.0f}곳) — 수요 폭넓음")
                    else:
                        miss = [_cn(c) for c in (_reg_set - set(sub['__id__'].astype(str)))]
                        miss = [x for x in miss if not x.startswith('고객(')]
                        bc = _bigcust(mts, val)
                        pr_note = [f"🎁 '{nm}' 기간인데도 저조" for nm, d in pr]
                        if miss:
                            bits.append("평소 사던 " + miss[0]
                                        + (f" 등 {len(miss)}곳" if len(miss) > 1 else "") + " 주문 없음")
                        elif _avg_cust and ncust <= _avg_cust * 0.7:
                            bits.append(f"👥 구매처 {ncust}곳뿐 (평소 {_avg_cust:.0f}곳)")
                        elif _has_bigorders and not bc:
                            bits.append("대량주문 없이 소량 주문만 (큰 주문이 없던 달)")
                        elif not pr_note and (_has_bigorders or _has_promo_month):
                            bits.append("평상시 수준 — 평균이 프로모션·대량주문 있던 달로 높아진 것")
                        elif not pr_note:
                            bits.append("주문이 평소보다 다소 적었음")
                        bits += pr_note
                    return bits

                _ins = []
                if _partial_m is not None and _partial_m in _mser.index:
                    _ins.append(f"**{_ml(_partial_m)} (집계 중)** {int(_mser.loc[_partial_m]):,}{unit}"
                                + " — 월 마감 전이라 평균/최저 비교에서 제외")
                if len(_dser):
                    _lm, _lv = _dser.index[-1], int(_dser.iloc[-1])
                    _xm, _xv = _dser.idxmax(), int(_dser.max())
                    _nm, _nv = _dser.idxmin(), int(_dser.min())
                    # 최근 달
                    _df = (_lv - _avg) / _avg * 100 if _avg else 0
                    _w = _why_month(_lm, _lv)
                    _ins.append(f"**최근 {_ml(_lm)}** {_lv:,}{unit} — 평균보다 "
                                + (f"**{_df:+.0f}%** " + ("많음 ▲" if _df >= 0 else "적음 ▼"))
                                + (" · " + " · ".join(_w) if _w else ""))
                    # 최다 달
                    if _xm != _lm and _xv > _avg:
                        _w = _why_month(_xm, _xv)
                        _ins.append(f"**최다 {_ml(_xm)}** {_xv:,}{unit}"
                                    + (" — " + " · ".join(_w) if _w else ""))
                    # 최저 달
                    if _nm != _lm and _nv < _avg * 0.7:
                        _w = _why_month(_nm, _nv)
                        _ins.append(f"**최저 {_ml(_nm)}** {_nv:,}{unit}"
                                    + (" — " + " · ".join(_w) if _w else ""))
                if _ins:
                    st.markdown("**💡 추이 자동 분석**")
                    for _b in _ins:
                        st.markdown("- " + _b)
                    st.caption("※ 대량주문 = 한 고객이 그 달 물량의 40%·10개 이상 차지 / 단골 = 최근 1년 중 절반 이상 구매한 곳")

    with prod_conv:
        st.subheader("🛒 상품별 재구매율")
        st.caption("이 상품을 산 고객 중 브루젠에서 다시 구매한 비율입니다. 높을수록 단골을 만드는 상품입니다.")

        conv_grade = st.radio("구분", ["전체", "사업자", "일반"], horizontal=True, key="conv_grade")

        # 분석 제외 상품 키워드 (회원권, 단종, 기타)
        EXCLUDE_KEYWORDS = ['사업자 회원 이용권', '나눔 서포터즈', '그린밸류', '플러스 원액', '바닐라']

        def is_excluded(product_name):
            if not isinstance(product_name, str):
                return False
            return any(kw in product_name for kw in EXCLUDE_KEYWORDS)

        o_conv = o[~o['__id__'].isin(emp_ids)].copy()

        # 등급 필터
        if conv_grade != "전체":
            grade_ids = set(m[m['__grade__'] == conv_grade]['__id__'])
            o_conv = o_conv[o_conv['__id__'].isin(grade_ids)]

        # 제외 상품 제거
        o_conv = o_conv[~o_conv['__product__'].apply(is_excluded)]
        o_conv_uniq = o_conv.drop_duplicates(subset=['__id__', '__order_no__'])

        # ── 상품별 구매 횟수 집계 → 해당 상품을 2회 이상 구매한 경우 재구매 ─
        prod_buyers = (
            o_conv.groupby(['__id__', '__product__'])['__order_no__']
            .nunique()
            .reset_index()
            .rename(columns={'__order_no__': 'product_orders'})
        )
        prod_buyers['재구매'] = prod_buyers['product_orders'] >= 2

        conv_agg = (
            prod_buyers.groupby('__product__')
            .agg(구매자수=('__id__', 'count'), 재구매자수=('재구매', 'sum'))
            .reset_index()
            .rename(columns={'__product__': '상품'})
        )
        conv_agg['재구매전환율'] = (conv_agg['재구매자수'] / conv_agg['구매자수'] * 100).round(1)
        conv_agg = conv_agg[conv_agg['구매자수'] >= 3]  # 샘플 3명 미만 제외
        conv_agg = conv_agg.sort_values('재구매전환율', ascending=False).reset_index(drop=True)
        conv_agg['순위'] = range(1, len(conv_agg) + 1)

        # 요약
        if len(conv_agg):
            top1 = conv_agg.iloc[0]
            bot1 = conv_agg.iloc[-1]
            c1, c2, c3 = st.columns(3)
            c1.metric("분석 대상 상품", f"{len(conv_agg):,}개")
            c2.metric("재구매율 1위",
                      f"{top1['재구매전환율']}%",
                      top1['상품'][:15] + ('…' if len(top1['상품']) > 15 else ''))
            c3.metric("재구매율 최하위",
                      f"{bot1['재구매전환율']}%",
                      bot1['상품'][:15] + ('…' if len(bot1['상품']) > 15 else ''))
            st.divider()

        # 차트
        if not conv_agg.empty:
            fig_conv = px.bar(
                conv_agg.sort_values('재구매전환율'),
                x='재구매전환율', y='상품',
                orientation='h',
                color='재구매전환율',
                color_continuous_scale=[[0, '#e2e8f0'], [0.5, '#7B2FBE'], [1, '#1565C0']],
                text='재구매전환율',
                height=max(320, len(conv_agg) * 44),
            )
            fig_conv.update_traces(
                texttemplate='%{x:.1f}%', textposition='outside',
                hovertemplate='%{y}<br>재구매율: %{x:.1f}%<br>구매자: %{customdata[0]:,}명<extra></extra>',
                customdata=conv_agg.sort_values('재구매전환율')[['구매자수']].values
            )
            fig_conv.update_layout(
                showlegend=False, coloraxis_showscale=False,
                plot_bgcolor='white', paper_bgcolor='white',
                xaxis=dict(title='재구매율 (%)', showgrid=True, gridcolor='#f0f0f0'),
                yaxis=dict(title=''),
                margin=dict(l=0, r=60, t=16, b=0),
            )
            st.plotly_chart(fig_conv, width='stretch')

            st.divider()

            # 상세 테이블 (클릭하면 구매자 목록)
            show_conv = conv_agg[['순위', '상품', '구매자수', '재구매자수', '재구매전환율']].copy()
            show_conv.columns = ['순위', '상품', '구매자(명)', '재구매자(명)', '재구매율(%)']
            event_conv = st.dataframe(
                show_conv, width='stretch', hide_index=True,
                on_select="rerun", selection_mode="single-row",
                column_config={
                    '재구매율(%)': st.column_config.ProgressColumn(
                        '재구매율(%)', min_value=0, max_value=100, format='%.1f%%'),
                }
            )
            selected_conv = getattr(getattr(event_conv, 'selection', None), 'rows', [])
            if selected_conv:
                sel_product = conv_agg.iloc[selected_conv[0]]['상품']
                st.divider()
                st.markdown(f"**📋 '{sel_product}' 구매자 목록**")

                # 해당 상품 구매자
                sel_ids = prod_buyers[prod_buyers['__product__'] == sel_product][['__id__', '재구매']].copy()
                sel_ids['재구매여부'] = sel_ids['재구매'].map({True: '✅ 재구매', False: '—'})

                # 이름/등급/상호/연락처
                m_info3 = m[['__id__', '__name__', '__grade__', '__상호__', '__phone__']].drop_duplicates('__id__')
                sel_ids = sel_ids.merge(m_info3, on='__id__', how='left')

                # 해당 상품 첫 구매일 & 최근 구매일
                prod_dates = (
                    o_conv[o_conv['__product__'] == sel_product]
                    .groupby('__id__')['__date__']
                    .agg(첫구매일='min', 최근구매일='max')
                    .reset_index()
                )
                # 누적 결제 (전체)
                pay_sum2 = o_conv.groupby('__id__')['__pay__'].sum().reset_index().rename(columns={'__pay__': '누적결제'})

                # 연락처: phone_lkp 활용 (없으면 m 테이블 fallback)
                sel_ids = sel_ids.merge(prod_dates, on='__id__', how='left')
                sel_ids = sel_ids.merge(pay_sum2, on='__id__', how='left')
                sel_ids['첫구매일']   = pd.to_datetime(sel_ids['첫구매일']).dt.strftime('%Y-%m-%d')
                sel_ids['최근구매일'] = pd.to_datetime(sel_ids['최근구매일']).dt.strftime('%Y-%m-%d')
                sel_ids['누적결제']   = sel_ids['누적결제'].round(0).astype(int)

                # 연락처: phone_lkp 우선 사용
                sel_ids['연락처'] = sel_ids['__id__'].map(phone_lkp)
                # phone_lkp에 없으면 m 테이블 __phone__ fallback
                m_phone = m[['__id__', '__phone__']].drop_duplicates('__id__').set_index('__id__')['__phone__']
                sel_ids['연락처'] = sel_ids.apply(
                    lambda r: r['연락처'] if pd.notna(r['연락처']) and str(r['연락처']) not in ('', 'None', 'nan')
                    else (m_phone.get(r['__id__'], '') or ''), axis=1
                )
                sel_ids['연락처'] = sel_ids['연락처'].replace({'None': '', 'nan': ''}).fillna('')

                sel_ids = sel_ids.sort_values('재구매여부', ascending=True)

                sel_ids['__상호__'] = sel_ids['__상호__'].fillna('').replace('nan', '').replace('None', '')
                show_sel = sel_ids[['재구매여부', '__name__', '__상호__', '__grade__', '연락처', '첫구매일', '최근구매일', '누적결제']].rename(columns={
                    '__name__': '이름', '__상호__': '상호', '__grade__': '등급'
                })
                st.dataframe(show_sel, width='stretch', hide_index=True,
                             column_config={
                                 '누적결제': st.column_config.NumberColumn('누적결제(원)', format="%d"),
                             })
            else:
                st.caption("↑ 행을 클릭하면 해당 상품 구매자 목록이 표시됩니다")

            st.markdown(
                '<div style="background:#f4f0ff;border-left:4px solid #7B2FBE;border-radius:6px;'
                'padding:14px 18px;margin-top:12px;font-size:0.93rem;line-height:1.75">'
                '💡 <b>재구매율이 높은 상품</b>은 한번 사면 계속 찾는 단골 상품입니다. '
                '재구매율이 낮은 상품은 선물용·일회성 구매가 많은 것으로, 구매 후 팔로업 쿠폰이 효과적입니다.'
                '</div>',
                unsafe_allow_html=True
            )


def render_member_analysis():
    """회원 분석 본문 (RFM 그룹 분류 + TOP 고액 + 이탈 위기)."""
    o = st.session_state['o']
    m = st.session_state['m']
    emp_ids = st.session_state.get('emp_ids', set())
    phone_lkp = st.session_state.get('phone_lkp', {})
    o_stats = get_order_stats(o)

    seg_rfm, seg_top, seg_risk = st.tabs(["🧩 그룹 분류(RFM)", "🏆 TOP 고액", "🚨 이탈 위기"])

    with seg_rfm:
        st.subheader("🧩 회원 세분화 (RFM)")
        st.caption("최근성(R)·구매빈도(F)·결제금액(M)을 기준으로 회원을 자동 분류합니다. 임직원은 제외했습니다.")

        rfm = build_rfm(o, o_stats, m, emp_ids)
        has_coupon = rfm['할인율'].notna().any()

        grp = (rfm.groupby('그룹')
               .agg(인원=('__id__', 'count'),
                    그룹매출=('M', 'sum'),
                    평균객단가=('객단가', 'mean'),
                    평균할인율=('할인율', 'mean'))
               .reindex(RFM_GROUPS).fillna(0))
        total_people = int(grp['인원'].sum())
        total_sales  = float(grp['그룹매출'].sum())

        # ── 그룹 카드 (클릭하면 아래에 해당 그룹 상세) ─────────
        if 'rfm_group' not in st.session_state:
            st.session_state['rfm_group'] = 'VIP'
        # 버튼 라벨 여러 줄 + 카드 느낌 스타일
        st.markdown(
            "<style>div[data-testid='stButton'] button p{white-space:pre-line;"
            "line-height:1.6;font-weight:700;}"
            "div[data-testid='stButton'] button{min-height:88px;border-radius:12px;}</style>",
            unsafe_allow_html=True)
        ccols = st.columns(6)
        for i, g in enumerate(RFM_GROUPS):
            label, _color, _ = RFM_GROUP_META[g]
            n   = int(grp.loc[g, '인원'])
            pct = (n / total_people * 100) if total_people else 0
            sel_now = (st.session_state['rfm_group'] == g)
            if ccols[i].button(f"{label}\n{n:,}명\n{pct:.1f}%",
                               key=f"rfmcard_{g}", width='stretch',
                               type=("primary" if sel_now else "secondary")):
                st.session_state['rfm_group'] = g
                st.rerun()
        st.caption(f"전체 분석 대상 {total_people:,}명 (임직원 제외) · 카드를 누르면 아래에 그룹 상세가 표시됩니다")

        st.divider()

        # ── 그룹별 요약 표 ────────────────────────────────────
        tbl = grp.reset_index()
        tbl['그룹'] = tbl['그룹'].map(lambda g: RFM_GROUP_META[g][0])
        tbl['비중(%)']      = (tbl['인원'] / total_people * 100).round(1) if total_people else 0
        tbl['그룹매출(원)']  = tbl['그룹매출'].round(0).astype('int64')
        tbl['매출비중(%)']  = (tbl['그룹매출'] / total_sales * 100).round(1) if total_sales else 0
        tbl['평균객단가(원)'] = tbl['평균객단가'].round(0).astype('int64')
        cols_show = ['그룹', '인원', '비중(%)', '그룹매출(원)', '매출비중(%)', '평균객단가(원)']
        if has_coupon:
            tbl['할인사용률(%)'] = tbl['평균할인율'].round(0).astype('int64')
            cols_show.append('할인사용률(%)')
        st.dataframe(
            tbl[cols_show], width='stretch', hide_index=True,
            column_config={
                '그룹매출(원)':   st.column_config.NumberColumn(format="%d"),
                '평균객단가(원)': st.column_config.NumberColumn(format="%d"),
                '비중(%)':        st.column_config.ProgressColumn('비중(%)', min_value=0, max_value=100, format='%.1f%%'),
            })
        if not has_coupon:
            st.caption("💡 쿠폰·적립금 할인사용률은 데이터 새로고침 후 표시됩니다. (사이드바 🔄)")

        st.divider()

        # ── 선택된 그룹(위 카드 클릭) 프로필 + 회원 목록 ───────
        sel_g = st.session_state.get('rfm_group', 'VIP')
        st.markdown(f"#### {RFM_GROUP_META[sel_g][0]} 그룹 상세")
        _, scolor, sdesc = RFM_GROUP_META[sel_g]
        sub = rfm[rfm['그룹'] == sel_g].copy()

        # 그룹 안내 박스 (위아래 여백)
        st.markdown(
            f'<div style="background:{scolor}11;border-left:4px solid {scolor};border-radius:8px;'
            f'padding:14px 18px;font-size:0.92rem;margin:12px 0 26px;">{sdesc}</div>',
            unsafe_allow_html=True)

        pc1, pc2, pc3, pc4 = st.columns(4)
        pc1.metric("회원 수", f"{len(sub):,}명")
        avg_aov = int(sub['객단가'].mean()) if len(sub) and sel_g != '미구매' else 0
        pc2.metric("평균 객단가", fmt_m(avg_aov))
        avg_m = int(sub['M'].mean()) if len(sub) and sel_g != '미구매' else 0
        pc3.metric("평균 누적결제", fmt_m(avg_m))
        if has_coupon and sel_g != '미구매' and len(sub):
            pc4.metric("할인 사용률", f"{sub['할인율'].mean():.0f}%")
        else:
            pc4.metric("할인 사용률", "-")

        st.markdown("<div style='height:26px'></div>", unsafe_allow_html=True)

        if sel_g != '미구매' and len(sub):
            # 선호 상품 TOP5
            gids = set(sub['__id__'])
            prod = (o[o['__id__'].astype(str).isin(gids)]
                    .groupby('__product__')['__qty__'].sum()
                    .sort_values(ascending=False).head(5))
            if len(prod):
                st.markdown(f"**🍶 {RFM_GROUP_META[sel_g][0]} 선호 상품 TOP 5**")
                ptbl = prod.reset_index()
                ptbl.columns = ['상품', '판매수량']
                ptbl['판매수량'] = ptbl['판매수량'].round(0).astype('int64')
                st.dataframe(ptbl, width='stretch', hide_index=True)
                st.markdown("<div style='height:26px'></div>", unsafe_allow_html=True)

        # 회원 목록 (행 클릭 시 아래에 상세 정보)
        st.markdown(f"**📋 {RFM_GROUP_META[sel_g][0]} 회원 목록 ({len(sub):,}명)**")
        show = sub.copy()
        show['상호'] = show['__상호__'].apply(clean_str)
        show['최근주문일'] = show['최근주문일'].apply(lambda v: fmt_d(v) if pd.notna(v) else '-')
        show['M']   = show['M'].round(0).astype('int64')
        show['객단가'] = show['객단가'].round(0).astype('int64')
        cols2 = ['__name__', '__grade__', '상호', 'F', 'M', '객단가', '최근주문일']
        rename2 = {'__name__': '이름', '__grade__': '등급', 'F': '주문수', 'M': '누적결제'}
        if has_coupon and sel_g != '미구매':
            show['할인율(%)'] = show['할인율'].round(0).astype('int64')
            cols2.append('할인율(%)')
        show = show.sort_values('M', ascending=False).reset_index(drop=True)
        event_seg = st.dataframe(
            show[cols2].rename(columns=rename2), width='stretch', hide_index=True, height=420,
            on_select="rerun", selection_mode="single-row",
            column_config={
                '누적결제': st.column_config.NumberColumn('누적결제(원)', format="%d"),
                '객단가':   st.column_config.NumberColumn('객단가(원)', format="%d"),
            })

        sel_seg = getattr(getattr(event_seg, 'selection', None), 'rows', [])
        if sel_seg:
            sel_id = str(show.iloc[sel_seg[0]]['__id__'])
            match_seg = m[m['__id__'].astype(str) == sel_id]
            if len(match_seg):
                st.divider()
                show_detail(o, match_seg.iloc[0], o_stats, phone_lkp)
            else:
                st.warning(f"선택된 회원(ID: {sel_id})을 찾을 수 없습니다.")
        else:
            st.caption("↑ 회원을 클릭하면 아래에 상세 정보가 표시됩니다")

        st.markdown(
            '<div style="background:#f4f0ff;border-left:4px solid #7B2FBE;border-radius:6px;'
            'padding:14px 18px;margin-top:14px;font-size:0.92rem;line-height:1.75">'
            '💡 <b>VIP·충성</b>은 혜택·신상품 우선 안내로 유지하고, <b>잠재이탈</b>은 재구매 쿠폰, '
            '<b>휴면</b>은 재활성 메시지, <b>미구매</b>는 첫 구매 유도 프로모션 대상입니다. '
            '<b>할인 사용률</b>이 낮은 그룹은 정가로도 구매하는 층이라 무리한 할인이 필요 없습니다.'
            '</div>', unsafe_allow_html=True)

    with seg_top:
        st.subheader("🏆 TOP 30 구매자")

        tp1, tp2 = st.columns(2)
        top_period = tp1.radio("기간", ["전체", "최근 1년"], horizontal=True, key="top_period")
        top_seg    = tp2.radio("구분", ["전체 TOP 30", "사업자 TOP 30", "일반 TOP 30"], horizontal=True, key="top_seg")

        # 기간 필터
        o_top = o[~o['__id__'].isin(emp_ids)].copy()
        if top_period == "최근 1년":
            cut1y = pd.Timestamp.today().normalize() - pd.DateOffset(years=1)
            o_top = o_top[o_top['__date__'] >= cut1y]

        # 등급 필터
        if top_seg == "사업자 TOP 30":
            target_ids = set(m[m['__grade__'] == '사업자']['__id__'])
            o_top = o_top[o_top['__id__'].isin(target_ids)]
        elif top_seg == "일반 TOP 30":
            target_ids = set(m[m['__grade__'] == '일반']['__id__'])
            o_top = o_top[o_top['__id__'].isin(target_ids)]

        # 집계
        top_agg = (
            o_top.groupby('__id__')
            .agg(
                누적결제=('__pay__', 'sum'),
                주문건수=('__order_no__', 'nunique'),
                최근주문일=('__date__', 'max'),
            )
            .reset_index()
            .sort_values('누적결제', ascending=False)
            .head(30)
            .reset_index(drop=True)
        )

        # 이름/등급 붙이기
        m_info = m[['__id__', '__name__', '__grade__']].drop_duplicates('__id__')
        top_agg = top_agg.merge(m_info, on='__id__', how='left')
        top_agg['최근주문일'] = top_agg['최근주문일'].dt.strftime('%Y-%m-%d')
        top_agg['순위'] = range(1, len(top_agg) + 1)

        show_top = top_agg[['__name__', '__grade__', '주문건수', '누적결제', '최근주문일']].rename(columns={
            '__name__': '이름', '__grade__': '등급'
        })
        show_top.index = top_agg['순위'].values    # 순위를 인덱스(좁은 줄번호 칸)로
        show_top.index.name = '순위'

        event_top = st.dataframe(
            show_top,
            width='stretch',
            hide_index=False,
            height=700,
            on_select="rerun",
            selection_mode="single-row",
            column_config={
                '누적결제': st.column_config.NumberColumn('누적결제(원)', format="%d"),
            }
        )

        selected_top = getattr(getattr(event_top, 'selection', None), 'rows', [])
        if selected_top:
            sel_id_top = top_agg.iloc[selected_top[0]]['__id__']
            match_top  = m[m['__id__'].astype(str) == str(sel_id_top)]
            if len(match_top):
                st.divider()
                show_detail(o, match_top.iloc[0], o_stats, phone_lkp)
        else:
            st.caption("↑ 행을 클릭하면 상세 정보가 표시됩니다")

    with seg_risk:
        st.subheader("🚨 이탈 위기 고객")
        st.caption("마지막 주문일이 본인 평균 구매 주기를 초과한 고객을 위험도 순으로 정렬합니다.")

        # 🔗 전 화면 통일 기준: o_stats의 '이탈위험'(평균 구매주기 초과) 집합을 그대로 사용
        #    → 상단 카드·요약·자동인사이트와 정확히 같은 고객/숫자가 됨 (재계산 안 함)
        cdf = o_stats[(o_stats['이탈위험'] == '이탈위험') &
                      (~o_stats.index.astype(str).isin(emp_ids))].copy()
        # o_stats 인덱스가 '__id__' 이므로, 같은 이름 컬럼을 만들면 merge 시 모호성 에러.
        # 인덱스를 컬럼으로 내리고 RangeIndex 로 리셋한다.
        cdf.insert(0, '__id__', cdf.index.astype(str))
        cdf = cdf.reset_index(drop=True)
        _cyc  = pd.to_numeric(cdf['구매주기_일'], errors='coerce')
        _days = pd.to_numeric(cdf['경과일'], errors='coerce')
        cdf['_overdue'] = _days - _cyc
        cdf['_ratio']   = _days / _cyc.where(_cyc > 0)

        # 위험도(세부 단계)도 동일한 ratio에서 파생
        def _sev(r):
            if pd.isna(r):   return '🟡 보통'
            if r >= 2.5:     return '🔴 매우 높음'
            elif r >= 1.8:   return '🟠 높음'
            else:            return '🟡 보통'
        cdf['위험도'] = cdf['_ratio'].apply(_sev)

        # 이름/등급/연락처 붙이기
        m_info2 = m[['__id__', '__name__', '__grade__', '__phone__']].drop_duplicates('__id__')
        cdf = cdf.merge(m_info2, on='__id__', how='left')

        churn_df = cdf.sort_values('_overdue', ascending=False).reset_index(drop=True)
        churn_df['마지막주문'] = pd.to_datetime(churn_df['최근주문일'], errors='coerce').dt.strftime('%Y-%m-%d')
        churn_df['평균주기']   = pd.to_numeric(churn_df['구매주기_일'], errors='coerce').fillna(0).round(0).astype(int).astype(str) + '일'
        churn_df['경과일수']   = pd.to_numeric(churn_df['경과일'], errors='coerce').fillna(0).round(0).astype(int).astype(str) + '일'
        churn_df['초과일수']   = '+' + churn_df['_overdue'].fillna(0).round(0).astype(int).astype(str) + '일'
        churn_df['누적결제']   = pd.to_numeric(churn_df['누적결제'], errors='coerce').fillna(0).round(0).astype(int)

        # 요약 지표
        r1, r2, r3 = st.columns(3)
        r1.metric("이탈 위기 고객", f"{len(churn_df):,}명")
        r2.metric("매우 높음 🔴",   f"{(churn_df['위험도']=='🔴 매우 높음').sum():,}명")
        r3.metric("높음 🟠",        f"{(churn_df['위험도']=='🟠 높음').sum():,}명")
        st.divider()

        # 위험도 필터
        risk_filter = st.radio("위험도 필터", ["전체", "🔴 매우 높음", "🟠 높음", "🟡 보통"],
                               horizontal=True, key="churn_risk")
        if risk_filter != "전체":
            churn_view = churn_df[churn_df['위험도'] == risk_filter].reset_index(drop=True)
        else:
            churn_view = churn_df.copy()

        show_churn = churn_view[['위험도', '__name__', '__grade__', '__phone__',
                                  '마지막주문', '평균주기', '경과일수', '초과일수', '누적결제']].rename(columns={
            '__name__': '이름', '__grade__': '등급', '__phone__': '연락처'
        })

        event_churn = st.dataframe(
            show_churn, width='stretch', hide_index=True, height=550,
            on_select="rerun", selection_mode="single-row",
            column_config={
                '누적결제': st.column_config.NumberColumn('누적결제(원)', format="%d"),
            }
        )
        selected_churn = getattr(getattr(event_churn, 'selection', None), 'rows', [])
        if selected_churn:
            sel_id_c = churn_view.iloc[selected_churn[0]]['__id__']
            match_c  = m[m['__id__'].astype(str) == str(sel_id_c)]
            if len(match_c):
                st.divider()
                show_detail(o, match_c.iloc[0], o_stats, phone_lkp)
        else:
            st.caption("↑ 행을 클릭하면 상세 정보가 표시됩니다")


# ═══════════════════════════════════════════════════════════════
# CRM — 액션 리스트 (연락할 고객 세그먼트 + 내보내기)
# ═══════════════════════════════════════════════════════════════
def _action_base(o, m, emp_ids):
    """o_stats(이탈위험·구매주기 등) + 회원정보 결합. 임직원 제외한 액션 베이스."""
    o_stats = get_order_stats(o)
    s = o_stats.copy()
    s.index = s.index.astype(str)
    s = s[~s.index.isin(set(str(e) for e in emp_ids))]
    mm = m.drop_duplicates('__id__').copy()
    mm['__id__'] = mm['__id__'].astype(str)
    cols = [c for c in ['__name__', '__상호__', '__grade__', '__phone__', '__업태__'] if c in mm.columns]
    s = s.join(mm.set_index('__id__')[cols], how='left')
    s['_cyc']   = pd.to_numeric(s['구매주기_일'], errors='coerce')
    s['_el']    = pd.to_numeric(s['경과일'], errors='coerce')
    s['_ratio'] = s['_el'] / s['_cyc']
    s['_cnt']   = pd.to_numeric(s['총주문수'], errors='coerce')
    return s


def _days_str(v):
    return f"{int(v)}일" if pd.notna(v) else ''


def _action_view(df):
    """액션 명단 표시·내보내기용 DataFrame."""
    return pd.DataFrame({
        '이름':         df['__name__'].fillna(''),
        '상호':         df['__상호__'].fillna(''),
        '등급':         df['__grade__'].fillna(''),
        '연락처':       df['__phone__'].fillna(''),
        '최근주문일':   pd.to_datetime(df['최근주문일'], errors='coerce').dt.strftime('%Y-%m-%d'),
        '최근주문품목': df['최근주문품목'].fillna(''),
        '누적결제':     pd.to_numeric(df['누적결제'], errors='coerce').fillna(0).astype(int),
        '경과일':       df['_el'].apply(_days_str),
        '평균구매주기': df['_cyc'].apply(_days_str),
    }).reset_index(drop=True)


def render_action_list():
    """오늘의 액션 리스트 — 연락할 고객 세그먼트 + 엑셀(CSV) 내보내기."""
    o = st.session_state['o']; m = st.session_state['m']
    emp_ids = st.session_state.get('emp_ids', set())
    s = _action_base(o, m, emp_ids)
    s = s[s['__grade__'] != '비회원']          # 연락 불가한 게스트 제외

    seg_churn = s[s['이탈위험'] == '이탈위험'].sort_values('누적결제', ascending=False)
    seg_soon  = s[(s['이탈위험'] == '양호') & (s['_ratio'] >= 0.8)].sort_values('_ratio', ascending=False)
    seg_new   = s[(s['_cnt'] == 1) & (s['_el'] >= 30) & (s['_el'] <= 365)].sort_values('_el')

    st.caption("⚠️ 모든 신호는 '마지막 데이터 업로드' 기준입니다. 명단을 내보내 전화·문자·쿠폰에 활용하세요.")
    c1, c2, c3 = st.columns(3)
    c1.metric("🔴 이탈위험", f"{len(seg_churn):,}명")
    c2.metric("🟡 재구매 임박", f"{len(seg_soon):,}명")
    c3.metric("🌱 신규 미전환", f"{len(seg_new):,}명")

    _today = datetime.date.today().isoformat()
    segs = [
        ('churn', '🔴 이탈위험 — 재활성 대상', seg_churn,
         '평균 구매주기를 넘긴 고객입니다. 재구매 쿠폰·안부 연락 대상.'),
        ('soon', '🟡 재구매 임박 — 쿠폰 타이밍', seg_soon,
         '곧 구매할 시점(주기의 80%↑)입니다. 지금 쿠폰을 주면 전환이 잘 됩니다.'),
        ('new', '🌱 신규 미전환 — 두 번째 구매 유도', seg_new,
         '한 번 사고 30일 넘게 안 돌아온 고객입니다. 재구매 유도가 핵심.'),
    ]
    for key, title, df, desc in segs:
        st.divider()
        st.subheader(f"{title}  ({len(df):,}명)")
        st.caption(desc)
        if len(df):
            view = _action_view(df)
            st.dataframe(view, width='stretch', hide_index=True)
            st.download_button("⬇️ 이 명단 엑셀(CSV)로 내보내기",
                               view.to_csv(index=False).encode('utf-8-sig'),
                               file_name=f"액션_{key}_{_today}.csv", mime="text/csv",
                               key=f"dl_action_{key}")
        else:
            st.info("해당 고객이 없습니다.")


# ═══════════════════════════════════════════════════════════════
# CRM — B2B 업체(사업자 회원) 관리
# ═══════════════════════════════════════════════════════════════
def render_b2b_accounts():
    """사업자 거래처 관리 — 발주 끊긴 경보 + 업체별 발주 추이 + 랭킹."""
    o = st.session_state['o']; m = st.session_state['m']
    emp_ids = st.session_state.get('emp_ids', set())
    biz_ids = set(m[m['__grade__'] == '사업자']['__id__'].astype(str))
    if not biz_ids:
        st.info("사업자 등급 회원이 없습니다.")
        return
    s = _action_base(o, m, emp_ids)
    s = s[s.index.isin(biz_ids)].copy()
    _sang = s['__상호__'].fillna('').astype(str).str.strip()
    s['업체명'] = _sang.where(_sang != '', s['__name__'].fillna(s.index.to_series()))

    o_biz = o[o['__id__'].astype(str).isin(biz_ids)].copy()
    today = pd.Timestamp.today().normalize()
    month_start = today.replace(day=1)
    this_month = set(o_biz[o_biz['__date__'] >= month_start]['__id__'].astype(str))
    cut = s[(s['이탈위험'] == '이탈위험') & (s['_cnt'] >= 2)].sort_values('누적결제', ascending=False)

    c1, c2, c3 = st.columns(3)
    c1.metric("🏢 사업자 거래처", f"{len(s):,}곳")
    c2.metric("📦 이번달 발주", f"{len(this_month & set(s.index)):,}곳")
    c3.metric("🚨 발주 끊긴 경보", f"{len(cut):,}곳")

    # ── 발주 끊긴 거래처 경보 ──────────────────────────────
    st.divider()
    st.subheader(f"🚨 발주 끊긴 거래처 ({len(cut):,}곳)")
    st.caption("평소 발주하던 업체가 평균 발주주기를 넘겼습니다. 안부 연락·재발주 제안 대상.")
    if len(cut):
        view = pd.DataFrame({
            '업체명':       cut['업체명'],
            '대표자':       cut['__name__'].fillna(''),
            '업태':         cut['__업태__'].fillna('') if '__업태__' in cut else '',
            '연락처':       cut['__phone__'].fillna(''),
            '최근발주일':   pd.to_datetime(cut['최근주문일'], errors='coerce').dt.strftime('%Y-%m-%d'),
            '최근발주품목': cut['최근주문품목'].fillna(''),
            '누적발주':     pd.to_numeric(cut['누적결제'], errors='coerce').fillna(0).astype(int),
            '경과일':       cut['_el'].apply(_days_str),
            '평균주기':     cut['_cyc'].apply(_days_str),
        }).reset_index(drop=True)
        st.dataframe(view, width='stretch', hide_index=True)
        st.download_button("⬇️ 발주 끊긴 거래처 내보내기 (CSV)",
                           view.to_csv(index=False).encode('utf-8-sig'),
                           file_name=f"B2B_발주끊김_{datetime.date.today().isoformat()}.csv",
                           mime="text/csv", key="dl_b2b_cut")
    else:
        st.info("발주 끊긴 거래처가 없습니다. 👍")

    # ── 업체별 발주 추이 ──────────────────────────────────
    st.divider()
    st.subheader("📈 업체별 발주 추이")
    order_by = s.sort_values('누적결제', ascending=False)
    ids = list(order_by.index)
    if ids:
        sel = st.selectbox("거래처 선택", ids, key="b2b_sel",
                           format_func=lambda i: str(order_by.loc[i, '업체명']))
        od = o_biz[o_biz['__id__'].astype(str) == str(sel)].dropna(subset=['__date__'])
        if len(od):
            tr = (od.assign(_m=od['__date__'].dt.to_period('M').dt.to_timestamp())
                  .groupby('_m', as_index=False)['__pay__'].sum().sort_values('_m'))
            tr['_mc'] = tr['_m'] + pd.Timedelta(days=15)
            tr['발주액'] = tr['__pay__'].round(0).astype(int)
            fig = px.bar(tr, x='_mc', y='발주액', height=300,
                         labels={'_mc': '', '발주액': '발주액(원)'},
                         color_discrete_sequence=['#7B2FBE'])
            fig.update_layout(margin=dict(l=0, r=10, t=34, b=0),
                              plot_bgcolor='white', paper_bgcolor='white',
                              title=dict(text=f"{order_by.loc[sel, '업체명']} — 월별 발주액",
                                         font=dict(size=14, color='#444')),
                              xaxis=dict(showgrid=False, dtick="M1", tickformat="%y-%m"),
                              yaxis=dict(gridcolor='#f0f0f0', tickformat=','))
            st.plotly_chart(fig, width='stretch')
        else:
            st.info("발주 이력이 없습니다.")

    # ── 발주 TOP 거래처 ───────────────────────────────────
    st.divider()
    st.subheader("🏆 발주 TOP 거래처 (누적)")
    top = order_by.head(20)
    tv = pd.DataFrame({
        '업체명':     top['업체명'],
        '업태':       top['__업태__'].fillna('') if '__업태__' in top else '',
        '누적발주':   pd.to_numeric(top['누적결제'], errors='coerce').fillna(0).astype(int),
        '총발주수':   pd.to_numeric(top['총주문수'], errors='coerce').fillna(0).astype(int),
        '최근발주일': pd.to_datetime(top['최근주문일'], errors='coerce').dt.strftime('%Y-%m-%d'),
        '상태':       top['이탈위험'],
    }).reset_index(drop=True)
    st.dataframe(tv, width='stretch', hide_index=True)


# ═══════════════════════════════════════════════════════════════
# 앱 본체
# ═══════════════════════════════════════════════════════════════
def main():
    _page_setup("브루젠 종합 현황")

    # ── 사이드바 ──────────────────────────────────────────────
    with st.sidebar:
        st.markdown("## 브루젠 분석")
        # 사이드바 버튼은 전역 카드 CSS(min-height) 영향 안 받게 높이 복원
        st.markdown(
            "<style>section[data-testid='stSidebar'] div[data-testid='stButton'] button"
            "{min-height:0!important;height:auto!important;padding:6px 14px!important;}</style>",
            unsafe_allow_html=True)
        st.divider()

        # ── 메뉴 (상단) ──────────────────────────────────────
        sidebar_menu()

        st.divider()

        # ── 데이터 / 새로고침 (하단) ─────────────────────────
        # 데모: 같은 폴더의 회원데이터.xlsx(가짜 데이터)를 읽는다. (어디에 받아도 작동)
        default = str(Path(__file__).parent / '회원데이터.xlsx')
        file_path = st.text_input("📁 데이터 파일 경로",
                                  value=st.session_state.get('_fp', default),
                                  key='_fp')

        # 작은 새로고침 버튼 (full-width 제거)
        _rc1, _rc2 = st.columns([1, 1])
        if _rc1.button("🔄 새로고침", type="primary"):
            # pkl 캐시 파일 삭제 (상품명 정규화 등 코드 변경 시 반드시 필요)
            try:
                cp = Path(file_path).with_suffix('.cache.pkl')
                if cp.exists():
                    cp.unlink()
            except:
                pass
            for k in ['data_path', 'data_sig', 'data_mtime', 'o', 'm', 'emp_ids',
                      'phone_lkp', 'order_stats', 'today_ids']:
                st.session_state.pop(k, None)
            st.rerun()

        if os.path.exists(file_path):
            mtime = os.path.getmtime(file_path)
            dt    = datetime.datetime.fromtimestamp(mtime)
            st.caption(f"파일 수정: {dt.strftime('%Y-%m-%d %H:%M')}")
            st.caption(f"분석 기준: {REPORT_START.strftime('%Y-%m-%d')} 이후")
            st.caption("🔴 = 전날 00:00 이후 주문")

    # ── 데이터 로드 ───────────────────────────────────────────
    if not os.path.exists(file_path):
        st.warning("📂 사이드바에서 데이터 파일 경로를 입력해주세요.")
        st.stop()

    o, m, emp_ids, phone_lkp, err = get_data(file_path)
    if err:
        st.error(f"파일 로드 오류:\n{err}")
        st.stop()

    o_stats   = get_order_stats(o)
    today_ids = get_today_ids(o)

    # ── 상단 지표 ──────────────────────────────────────────────
    st.title("브루젠 종합 현황")

    bm_cnt    = int(m['__grade__'].eq('비회원').sum())
    total_raw = len(m) - bm_cnt          # 비회원 제외
    emp_cnt   = len(m[m['__id__'].astype(str).isin(emp_ids)])
    total_m   = total_raw - emp_cnt
    # 사업자 회원 = 등급 '사업자' (목록 필터·등급 드롭다운과 동일 기준으로 통일)
    biz_cnt = int((m['__grade__'] == '사업자').sum())

    risk_cnt = (int(((o_stats['이탈위험'] == '이탈위험') &
                     (~o_stats.index.astype(str).isin(emp_ids))).sum())
                if '이탈위험' in o_stats.columns else 0)

    if 'card_filter' not in st.session_state:
        st.session_state['card_filter'] = ''

    cf = st.session_state['card_filter']

    # ── CSS: 카드 iframe 뒤에 오는 숨겨진 버튼 행을 빠르게 숨김 ───────────
    st.markdown("""<style>
/* 숨겨진 필터 버튼 행 숨기기 - stCustomComponentV1 뒤에 오는 stHorizontalBlock */
[data-testid="stCustomComponentV1"] ~ [data-testid="stHorizontalBlock"],
div:has(>[data-testid="stCustomComponentV1"]) ~ div > [data-testid="stHorizontalBlock"],
div:has(>[data-testid="stCustomComponentV1"]) ~ div[data-testid="stHorizontalBlock"],
[data-testid="element-container"]:has([data-testid="stCustomComponentV1"])
  ~ [data-testid="element-container"] > [data-testid="stHorizontalBlock"] {
    display: none !important;
    height: 0 !important;
    overflow: hidden !important;
    margin: 0 !important;
    padding: 0 !important;
}
</style>""", unsafe_allow_html=True)

    # ── 아름다운 HTML 카드 (components.html → iframe에서 JS 실행 가능) ──────

    def _cs(fkey):   # card style
        return "border-color:#7B2FBE;background:#f4f0ff;" if cf == fkey else "border-color:#e2e8f0;background:#fff;"
    def _ts(fkey):   # title color
        return "color:#7B2FBE;" if cf == fkey else "color:#888888;"
    def _vs(fkey):   # value color
        if fkey == 'risk':
            return "color:#7B2FBE;" if cf == fkey else "color:#E53935;"
        return "color:#7B2FBE;" if cf == fkey else "color:#1a1a1a;"

    _sub2 = "전날 00:00 이후" if today_ids else ""
    _sub2_html = f'<div class="card-sub">{_sub2}</div>' if _sub2 else ""

    _cards_html = f"""<!DOCTYPE html>
<html><head><meta charset="utf-8">
<style>
  *{{box-sizing:border-box;margin:0;padding:0;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI','Noto Sans KR',sans-serif;}}
  html,body{{background:transparent;overflow:hidden;}}
  .grid{{display:grid;grid-template-columns:repeat(4,1fr);gap:14px;padding:2px 2px 6px 2px;}}
  .card{{
    border:1.5px solid #e2e8f0;border-radius:14px;
    padding:22px 24px 18px;background:#fff;
    cursor:pointer;height:155px;
    display:flex;flex-direction:column;justify-content:flex-start;
    user-select:none;
    transition:border-color .15s,background .15s,box-shadow .15s,transform .1s;
  }}
  .card:hover{{border-color:#7B2FBE!important;background:#faf8ff!important;
               box-shadow:0 3px 14px rgba(123,47,190,.10);transform:translateY(-1px);}}
  .card:active{{transform:translateY(0);}}
  .title{{font-size:.85rem;font-weight:600;margin-bottom:10px;}}
  .value{{font-size:2.5rem;font-weight:800;line-height:1.05;}}
  .card-sub{{font-size:.73rem;color:#aaa;margin-top:7px;}}
</style>
</head><body>
<div class="grid">
  <div class="card" style="{_cs('')}" onclick="bc('TOTAL')">
    <div class="title" style="{_ts('')}">전체 회원</div>
    <div class="value" style="{_vs('')}">{total_raw:,}명</div>
  </div>
  <div class="card" style="{_cs('recent')}" onclick="bc('RECENT')">
    <div class="title" style="{_ts('recent')}">최근 주문자</div>
    <div class="value" style="{_vs('recent')}">{len(today_ids)}명</div>
    {_sub2_html}
  </div>
  <div class="card" style="{_cs('biz')}" onclick="bc('BIZ')">
    <div class="title" style="{_ts('biz')}">사업자 회원</div>
    <div class="value" style="{_vs('biz')}">{biz_cnt:,}명</div>
  </div>
  <div class="card" style="{_cs('risk')}" onclick="bc('RISK')">
    <div class="title" style="{_ts('risk')}">이탈위험</div>
    <div class="value" style="{_vs('risk')}">{risk_cnt:,}명</div>
  </div>
</div>
<script>
(function(){{
  // ── 카드 클릭 → 숨겨진 Streamlit 버튼 클릭 ──────────────────
  function bc(fkey) {{
    try {{
      var pdoc = window.parent.document;
      // 1) 어느 탭에 있든 '전체 회원' 탭으로 먼저 전환
      var tabs = pdoc.querySelectorAll('button[role="tab"]');
      for (var t=0; t<tabs.length; t++) {{
        if ((tabs[t].innerText||'').indexOf('전체 회원') !== -1) {{ tabs[t].click(); break; }}
      }}
      // 2) 숨겨진 필터 버튼 클릭 (필터 적용 + 새로고침)
      var btns = pdoc.querySelectorAll('button');
      for (var i=0; i<btns.length; i++) {{
        if ((btns[i].innerText||'').trim() === fkey) {{ btns[i].click(); return; }}
      }}
    }} catch(e) {{ console.error('card click error:', e); }}
  }}
  window.bc = bc;

  // ── TOTAL/RECENT/BIZ/RISK 버튼을 텍스트로 찾아서 직접 숨김 ──
  // CSS 선택자 방식은 Streamlit DOM 구조에 의존적이라 불안정 → JS로 직접 처리
  var HIDE_TARGETS = {{'TOTAL':1,'RECENT':1,'BIZ':1,'RISK':1}};
  function hideHiddenButtons() {{
    try {{
      var pdoc = window.parent.document;
      var btns = pdoc.querySelectorAll('button');
      for (var i = 0; i < btns.length; i++) {{
        var txt = (btns[i].innerText || '').trim();
        if (HIDE_TARGETS[txt]) {{
          // 버튼 → column div → stHorizontalBlock → element-container 순으로 올라가서 숨김
          var hblock = btns[i].closest('[data-testid="stHorizontalBlock"]');
          var target = hblock ? (hblock.parentElement || hblock) : btns[i].parentElement;
          if (target) {{
            target.style.setProperty('display', 'none', 'important');
            target.style.setProperty('height', '0', 'important');
            target.style.setProperty('overflow', 'hidden', 'important');
            target.style.setProperty('margin', '0', 'important');
            target.style.setProperty('padding', '0', 'important');
          }}
        }}
      }}
    }} catch(e) {{ /* silent */ }}
  }}

  // 즉시 실행 + 0.3초마다 반복 (React 리렌더 후에도 재적용)
  hideHiddenButtons();
  setInterval(hideHiddenButtons, 300);
}})();
</script>
</body></html>"""

    components.html(_cards_html, height=170, scrolling=False)

    # ── 숨겨진 Streamlit 버튼 (카드 아래, JS+CSS로 숨김) ─────────────────
    _hc1, _hc2, _hc3, _hc4 = st.columns(4)
    with _hc1:
        _btn_total  = st.button("TOTAL",  key="hbtn_total",  width='stretch')
    with _hc2:
        _btn_recent = st.button("RECENT", key="hbtn_recent", width='stretch')
    with _hc3:
        _btn_biz    = st.button("BIZ",    key="hbtn_biz",    width='stretch')
    with _hc4:
        _btn_risk   = st.button("RISK",   key="hbtn_risk",   width='stretch')

    if _btn_total:
        st.session_state['card_filter'] = '' if cf == '' else ''
        st.rerun()
    if _btn_recent:
        st.session_state['card_filter'] = '' if cf == 'recent' else 'recent'
        st.rerun()
    if _btn_biz:
        st.session_state['card_filter'] = '' if cf == 'biz' else 'biz'
        st.rerun()
    if _btn_risk:
        st.session_state['card_filter'] = '' if cf == 'risk' else 'risk'
        st.rerun()

    st.divider()

    tab_overview, tab_all, tab_week = st.tabs(
        ["📊 요약", "👥 전체 회원", "📅 이번주 주문"])

    # ══ 탭: 요약 (대표님 한눈에) ══════════════════════════════
    with tab_overview:
        st.subheader("📊 이번 달 핵심 요약")

        today_n = pd.Timestamp.today().normalize()
        o_ne = o[~o['__id__'].astype(str).isin(emp_ids)].copy()
        d30, d60 = today_n - pd.Timedelta(days=30), today_n - pd.Timedelta(days=60)
        cur_o  = o_ne[o_ne['__date__'] > d30]
        prev_o = o_ne[(o_ne['__date__'] > d60) & (o_ne['__date__'] <= d30)]
        rev_cur, rev_prev = int(cur_o['__pay__'].sum()), int(prev_o['__pay__'].sum())
        ord_cur, ord_prev = int(cur_o['__order_no__'].nunique()), int(prev_o['__order_no__'].nunique())

        new_this_month = 0
        if '__signup__' in m.columns:
            _sm = pd.to_datetime(m['__signup__'], errors='coerce')
            _mask = ((_sm.dt.to_period('M') == today_n.to_period('M')) &
                     (m['__grade__'] != '비회원'))
            new_this_month = int(_mask.sum())

        k1, k2, k3, k4 = st.columns(4)
        k1.metric("전체 회원", f"{total_raw:,}명",
                  delta=(f"+{new_this_month}명 이번 달" if new_this_month else None))
        k2.metric("최근 30일 매출", fmt_m(rev_cur), delta=f"{rev_cur - rev_prev:+,}원")
        k3.metric("최근 30일 주문", f"{ord_cur:,}건", delta=int(ord_cur - ord_prev))
        k4.metric("이탈 위기 고객", f"{risk_cnt:,}명")
        st.caption("증감은 직전 30일과 비교 · 전체 회원 증감은 이번 달 신규 가입 수")

        st.divider()

        rfm_ov = build_rfm(o, o_stats, m, emp_ids)
        cc1, cc2 = st.columns(2)
        with cc1:
            st.markdown("**📈 회원 증가 추이** (월별 누적)")
            smb = (pd.to_datetime(m.loc[(m['__grade__'] != '비회원'), '__signup__'],
                   errors='coerce').dropna()
                   if '__signup__' in m.columns else pd.Series([], dtype='datetime64[ns]'))
            if len(smb):
                cum = smb.dt.to_period('M').value_counts().sort_index().cumsum().tail(8)
                dfg = pd.DataFrame({'월': cum.index.astype(str), '누적 회원': cum.values})
                figg = px.line(dfg, x='월', y='누적 회원', markers=True, text='누적 회원',
                               color_discrete_sequence=['#3d5a40'], height=290)
                figg.update_traces(texttemplate='%{y:,}', textposition='top center',
                                   line=dict(width=2.5), marker=dict(size=7),
                                   cliponaxis=False,
                                   hovertemplate='%{x}<br>누적 %{y:,}명<extra></extra>')
                figg.update_layout(margin=dict(l=0, r=12, t=26, b=0), plot_bgcolor='white',
                                   paper_bgcolor='white', showlegend=False,
                                   xaxis=dict(title='', showgrid=False),
                                   yaxis=dict(visible=False))
                st.plotly_chart(figg, width='stretch')
            else:
                st.info("가입일 데이터가 아직 없어요. 사이드바 🔄 새로고침 후 표시됩니다.")
        with cc2:
            st.markdown("**🍩 구매 회원 세그먼트** (RFM)")
            seg = rfm_ov['그룹'].value_counts().reindex(RFM_GROUPS).fillna(0)
            nobuy_n = int(seg.get('미구매', 0))
            bseg = seg.drop('미구매', errors='ignore')
            bseg = bseg[bseg > 0]
            total_buyers = int(bseg.sum())
            if total_buyers > 0:
                figd = px.pie(values=bseg.values, hole=0.62, height=290,
                              names=[RFM_GROUP_META[g][0] for g in bseg.index],
                              color_discrete_sequence=[RFM_GROUP_META[g][1] for g in bseg.index])
                figd.update_traces(textinfo='percent', textposition='inside', sort=False,
                                   hovertemplate='%{label}<br>%{value:,}명 (%{percent})<extra></extra>')
                figd.update_layout(margin=dict(l=0, r=0, t=10, b=0),
                                   legend=dict(orientation='h', y=-0.12, x=0),
                                   annotations=[dict(text=f'구매회원<br><b>{total_buyers:,}명</b>',
                                                     x=0.5, y=0.5, font_size=15, showarrow=False)])
                st.plotly_chart(figd, width='stretch')
            else:
                st.info("구매 회원이 없습니다.")
            st.caption(f"⬜ 미구매(미전환) {nobuy_n:,}명은 도넛에서 제외 — 첫 구매 유도 대상")

        st.divider()

        st.markdown(
            "<div style='letter-spacing:0.09em;font-size:0.72rem;font-weight:700;"
            "color:#b08d57;margin-bottom:1px;'>AUTO INSIGHT</div>"
            "<div style='font-size:1.25rem;font-weight:800;color:#1a1a1a;"
            "letter-spacing:-0.01em;'>자동 인사이트</div>"
            "<div style='font-size:0.84rem;color:#9ca3af;margin:2px 0 14px;'>"
            "규칙 기반으로 자동 생성되는 요약</div>",
            unsafe_allow_html=True)

        insights = []   # (icon, tint, title, body)
        if rev_prev > 0:
            pct = (rev_cur - rev_prev) / rev_prev * 100
            up = pct >= 0
            insights.append((
                '📈' if up else '📉',
                '#ecfdf5' if up else '#fef2f2',
                f"매출 {'▲' if up else '▼'} {abs(pct):.0f}%",
                f"최근 30일 매출 {rev_cur:,}원으로 직전 30일 대비 "
                f"<b>{abs(pct):.0f}% {'상승' if up else '감소'}</b>했습니다."))
        tot_M = rfm_ov['M'].sum()
        vip_ov = rfm_ov[rfm_ov['그룹'] == 'VIP']
        if tot_M > 0 and len(vip_ov):
            insights.append((
                '🏆', '#f4f0ff',
                "VIP가 매출 견인",
                f"VIP <b>{len(vip_ov)}명</b>이 전체 구매액의 "
                f"<b>{vip_ov['M'].sum() / tot_M * 100:.0f}%</b>를 차지합니다. "
                f"핵심 고객 유지가 매출 방어의 관건입니다."))
        risk_ids = (set(o_stats[(o_stats['이탈위험'] == '이탈위험') &
                                (~o_stats.index.astype(str).isin(emp_ids))].index.astype(str))
                    if '이탈위험' in o_stats.columns else set())
        risk_vip = rfm_ov[(rfm_ov['__id__'].astype(str).isin(risk_ids)) &
                          (rfm_ov['그룹'].isin(['VIP', '충성']))]
        if risk_cnt:
            extra = (f" 그 중 <b>VIP·충성 {len(risk_vip)}명</b>은 우선 리마인드 대상입니다."
                     if len(risk_vip) else "")
            insights.append((
                '⚠️', '#fffbeb',
                "이탈 위기 주의",
                f"이탈 위기 고객이 <b>{risk_cnt}명</b>입니다.{extra}"))
        if new_this_month:
            insights.append((
                '🌱', '#eff6ff',
                "신규 유입",
                f"이번 달 신규 가입 <b>{new_this_month}명</b>. "
                f"첫 구매 전환용 웰컴 혜택을 검토해보세요."))
        nobuy = int((rfm_ov['그룹'] == '미구매').sum())
        if nobuy:
            insights.append((
                '🛒', '#f3f4f6',
                "미전환 회원",
                f"가입했지만 아직 구매 안 한 회원이 <b>{nobuy}명</b>입니다. "
                f"첫 구매 유도 프로모션 대상입니다."))

        cards_html = ""
        for icon, tint, ttl, body in insights[:5]:
            cards_html += (
                "<div style='display:flex;gap:14px;align-items:flex-start;"
                "background:#ffffff;border:1px solid #ecebe7;border-radius:16px;"
                "padding:15px 18px;margin-bottom:12px;"
                "box-shadow:0 1px 3px rgba(0,0,0,0.05);'>"
                f"<div style='flex:none;width:38px;height:38px;border-radius:11px;"
                f"background:{tint};display:flex;align-items:center;"
                f"justify-content:center;font-size:1.15rem;'>{icon}</div>"
                "<div style='flex:1;min-width:0;'>"
                f"<div style='font-weight:700;font-size:0.98rem;color:#1a1a1a;"
                f"margin-bottom:3px;'>{ttl}</div>"
                f"<div style='font-size:0.88rem;color:#6b7280;line-height:1.65;'>{body}</div>"
                "</div></div>")
        st.markdown(cards_html, unsafe_allow_html=True)

        # ── 이탈 위기 고객 바로 보기 (누구인지 + 연락처) ───────────
        if risk_cnt:
            with st.expander(f"🔴 이탈 위기 고객 {risk_cnt}명 — 누구인지 보기"):
                st.caption("⭐ = VIP·충성 우선 리마인드 대상 · 누적결제 큰 순")
                rt = rfm_ov[rfm_ov['__id__'].astype(str).isin(risk_ids)].copy()
                rt['__id__'] = rt['__id__'].astype(str)
                ph_map = m.drop_duplicates('__id__').set_index('__id__')['__phone__']
                rt['연락처']     = rt['__id__'].map(ph_map).fillna('').replace(list(NONE_VALS), '')
                vip_set = set(risk_vip['__id__'].astype(str))
                rt['우선']       = rt['__id__'].apply(lambda x: '⭐' if x in vip_set else '')
                rt['최근주문']   = rt['최근주문일'].apply(fmt_d)
                rt['누적결제']   = pd.to_numeric(rt['M'], errors='coerce').fillna(0).astype(int)
                rt = rt.rename(columns={'__name__': '이름', '__grade__': '등급', '그룹': 'RFM그룹'})
                rt = rt.sort_values(['우선', '누적결제'], ascending=[False, False])
                st.dataframe(
                    rt[['우선', '이름', '등급', 'RFM그룹', '연락처', '최근주문', '누적결제']],
                    hide_index=True, width='stretch', height=min(430, 45 + 36 * len(rt)),
                    column_config={'누적결제': st.column_config.NumberColumn('누적결제(원)', format="%d")},
                )
        st.caption("※ 규칙 기반 자동 요약입니다. 상세 수치는 각 탭에서 확인하세요.")

    # ══ 탭: 전체 회원 ════════════════════════════════════════
    with tab_all:
        # ── 필터 / 검색 ──────────────────────────────────────
        fa, fb, fc = st.columns([3, 2, 1])
        search_q      = fa.text_input("검색", placeholder="🔍 이름 / 상호 / 아이디 검색", label_visibility="collapsed")
        grade_filter  = fb.multiselect("등급", ['사업자', '일반', '임직원', '비회원'],
                                       placeholder="등급 전체", label_visibility="collapsed")
        show_today_only = fc.checkbox("🔴 최근 주문자")

        display_df, raw_m = build_table(m, o_stats, today_ids, phone_lkp,
                                        emp_ids, grade_filter)

        # 카드 클릭 필터
        _cf = st.session_state.get('card_filter', '')
        if _cf == "recent":
            _rids = set(str(i) for i in today_ids)
            display_df = display_df[display_df['_id'].astype(str).isin(_rids)].reset_index(drop=True)
            raw_m      = raw_m[raw_m['__id__'].astype(str).isin(_rids)].reset_index(drop=True)
        elif _cf == "biz":
            display_df = display_df[display_df['등급'] == '사업자'].reset_index(drop=True)
            raw_m      = raw_m[raw_m['__grade__'] == '사업자'].reset_index(drop=True)
        elif _cf == "risk":
            _rids = set(o_stats[(o_stats['이탈위험'] == '이탈위험') &
                                (~o_stats.index.astype(str).isin(emp_ids))].index.astype(str)) if '이탈위험' in o_stats.columns else set()
            display_df = display_df[display_df['_id'].astype(str).isin(_rids)].reset_index(drop=True)
            raw_m      = raw_m[raw_m['__id__'].astype(str).isin(_rids)].reset_index(drop=True)

        if show_today_only:
            display_df = display_df[display_df[''] == '🔴'].reset_index(drop=True)
            raw_m      = raw_m[raw_m['_today']].reset_index(drop=True)

        if search_q:
            sq = search_q.strip()
            mask = (
                display_df['이름'].astype(str).str.contains(sq, case=False, na=False) |
                display_df['상호'].astype(str).str.contains(sq, case=False, na=False) |
                display_df['_id'].astype(str).str.contains(sq, case=False, na=False)
            )
            disp_ids = display_df[mask]['_id'].tolist()
            display_df = display_df[mask].reset_index(drop=True)
            raw_m      = raw_m[raw_m['__id__'].astype(str).isin(disp_ids)].reset_index(drop=True)

        show_cols = [c for c in display_df.columns if c != '_id']

        _bm_in_display = (display_df['등급'] == '비회원').sum() if '등급' in display_df.columns else 0
        _mem_in_display = len(display_df) - _bm_in_display
        _hdr = f"👥 회원 목록  ({_mem_in_display:,}명"
        if _bm_in_display > 0:
            _hdr += f" + 비회원 {_bm_in_display}명"
        _hdr += ")"
        st.subheader(_hdr)
        if today_ids:
            cutoff = (pd.Timestamp.today().normalize() - pd.Timedelta(days=1)).strftime('%Y-%m-%d')
            st.caption(f"🔴 {cutoff} 이후 주문자 {len(today_ids)}명 상단 표시")

        display_df[show_cols] = display_df[show_cols].replace({None: '-', 'None': '-', 'nan': '-', float('nan'): '-'})
        event = st.dataframe(
            display_df[show_cols],
            width='stretch',
            hide_index=True,
            height=460,
            on_select="rerun",
            selection_mode="single-row",
            column_config={
                '':               st.column_config.TextColumn('', width=30),
                '12개월 구매(원)': st.column_config.NumberColumn('12개월 구매(원)', format="%d"),
                '누적결제(원)':    st.column_config.NumberColumn('누적결제(원)',    format="%d"),
            }
        )

        selected = getattr(getattr(event, 'selection', None), 'rows', [])
        if selected:
            sel_id = display_df.iloc[selected[0]]['_id']
            match  = raw_m[raw_m['__id__'].astype(str) == sel_id]
            if len(match):
                st.divider()
                show_detail(o, match.iloc[0], o_stats, phone_lkp)
            else:
                st.warning(f"선택된 ID({sel_id})를 찾을 수 없습니다.")
        else:
            st.caption("↑ 행을 클릭하면 상세 정보가 표시됩니다")

    # ══ 탭: 이번주 주문 ══════════════════════════════════════
    with tab_week:
        weekly_df = build_weekly_table(o, m, o_stats, emp_ids)

        if weekly_df.empty:
            st.info("최근 7일 이내 주문자가 없습니다.")
        else:
            st.subheader(f"📅 이번주 주문  ({len(weekly_df):,}건)")
            cutoff_w = (pd.Timestamp.today().normalize() - pd.Timedelta(days=7)).strftime('%Y-%m-%d')
            st.caption(f"{cutoff_w} 이후 주문 기준")

            show_cols_w = [c for c in weekly_df.columns if c != '_id']
            weekly_df[show_cols_w] = weekly_df[show_cols_w].replace({None: '-', 'None': '-', 'nan': '-'})
            event_w = st.dataframe(
                weekly_df[show_cols_w],
                width='stretch',
                hide_index=True,
                height=460,
                on_select="rerun",
                selection_mode="single-row",
                column_config={
                    '주문금액': st.column_config.NumberColumn('주문금액', format="%d"),
                    '누적결제': st.column_config.NumberColumn('누적결제', format="%d"),
                }
            )

            selected_w = getattr(getattr(event_w, 'selection', None), 'rows', [])
            if selected_w:
                sel_id_w = weekly_df.iloc[selected_w[0]]['_id']
                match_w  = m[m['__id__'].astype(str) == sel_id_w]
                if len(match_w):
                    st.divider()
                    show_detail(o, match_w.iloc[0], o_stats, phone_lkp)
            else:
                st.caption("↑ 행을 클릭하면 상세 정보가 표시됩니다")


if __name__ == '__main__':
    main()
