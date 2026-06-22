"""
브루젠 프로모션 분석 페이지
- 프로모션 등록 / 저장 / 선택 분석
"""
import streamlit as st
import streamlit.components.v1 as components
import plotly.express as px
import pandas as pd
import datetime
import json
import os
from pathlib import Path
import app_streamlit as core

st.set_page_config(
    page_title="프로모션 분석 | 브루젠",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown("""
<style>
/* 기본 사이드바 nav 숨김 */
[data-testid="stSidebarNav"] { display: none !important; }
/* 커스텀 nav 버튼 스타일 */
[data-testid="stSidebar"] [data-testid="stPageLink"] a {
    display: flex; align-items: center; gap: 8px;
    padding: 9px 14px; border-radius: 8px; margin: 2px 0;
    font-size: 0.92rem; font-weight: 500; color: #374151;
    text-decoration: none; transition: background 0.15s;
}
[data-testid="stSidebar"] [data-testid="stPageLink"] a:hover { background: #f3f4f6; }
[data-testid="stSidebar"] [data-testid="stPageLink-active"] a {
    background: #f4f0ff; color: #7B2FBE; font-weight: 700;
}
/* 인사이트 박스 */
.insight-box {
    background: #f4f0ff; border-left: 4px solid #7B2FBE;
    border-radius: 6px; padding: 14px 18px; margin: 10px 0;
    font-size: 0.93rem; line-height: 1.75;
}
.insight-warn  { background: #fffbeb; border-left-color: #f59e0b; }
.insight-good  { background: #f0fdf4; border-left-color: #22c55e; }
.insight-bad   { background: #fff1f2; border-left-color: #ef4444; }
</style>
""", unsafe_allow_html=True)

# ── 프로모션 저장 파일 ────────────────────────────────────
PROMO_FILE = Path(__file__).parent.parent / "promotions.json"

def load_promotions():
    if PROMO_FILE.exists():
        try:
            return json.loads(PROMO_FILE.read_text(encoding="utf-8"))
        except:
            return []
    return []

def save_promotions(promos):
    PROMO_FILE.write_text(json.dumps(promos, ensure_ascii=False, indent=2), encoding="utf-8")

# ── 유틸 ──────────────────────────────────────────────────
def fmt_m(v):
    try:
        n = int(float(v))
        return f'{n:,}원' if n > 0 else '-'
    except:
        return '-'

def metric_c(label, value_str, delta_str=None, is_up=True, muted=False, neutral=False):
    """바 차트와 정렬되는 가운데 정렬 metric"""
    if muted or delta_str is None:
        d_html = ''
    elif neutral:
        # 화살표 없이 회색 텍스트
        d_html = f'<div style="color:#6b7280;font-size:0.82rem;margin-top:3px">{delta_str}</div>'
    else:
        color = '#22c55e' if is_up else '#ef4444'
        arrow = '↑' if is_up else '↓'
        d_html = f'<div style="color:{color};font-size:0.82rem;margin-top:3px">{arrow} {delta_str}</div>'
    return f"""<div style="text-align:center;padding:10px 4px 6px">
  <div style="font-size:0.82rem;color:#6b7280;font-weight:500;letter-spacing:-0.01em">{label}</div>
  <div style="font-size:1.85rem;font-weight:700;line-height:1.2;margin-top:4px;letter-spacing:-0.02em">{value_str}</div>
  {d_html}
</div>"""


@st.cache_data(show_spinner=False)
def load_product_list():
    """기준표(대표명)를 '분류별 순서'로 정렬해 반환 — 사은품·할인상품 드롭다운용.
    분류 순서대로 묶고, 같은 분류 안에선 기준표 등장 순서를 유지한다."""
    CAT_ORDER = ['스틱', '원액', '액상', '원두', '선물세트', '과채', '굿즈',
                 '사업자 이용권', '서포터즈']
    rows = []  # (분류, 기준표행번호, 대표명)
    base = Path(__file__).parent.parent / "기준표.xlsx"
    if base.exists():
        try:
            df = pd.read_excel(base, dtype=str)
            rep = next((c for c in df.columns if '대표' in str(c)), None)
            cat = next((c for c in df.columns if '분류' in str(c)), None)
            seen = set()
            for i, r in df.iterrows():
                name = str(r[rep]).strip() if rep else ''
                category = str(r[cat]).strip() if cat else ''
                if name and name != 'nan' and name not in seen and '배송비' not in name:
                    seen.add(name)
                    rows.append((category, i, name))
        except Exception:
            pass
    rows.sort(key=lambda t: (CAT_ORDER.index(t[0]) if t[0] in CAT_ORDER else len(CAT_ORDER), t[1]))
    return [name for _, _, name in rows]


# ── 사이드바 ──────────────────────────────────────────────
with st.sidebar:
    st.markdown("## 브루젠 분석")
    st.divider()
    fp = st.session_state.get('_fp', '')
    if fp and os.path.exists(fp):
        import datetime as _dt
        mtime = os.path.getmtime(fp)
        st.caption(f"파일 수정: {_dt.datetime.fromtimestamp(mtime).strftime('%Y-%m-%d %H:%M')}")
    st.caption("← 종합 현황에서 데이터 로드 후 사용")
    st.divider()
    core.sidebar_menu()

# ── 데이터 체크 ────────────────────────────────────────────
if 'o' not in st.session_state or 'm' not in st.session_state:
    st.title("📈 프로모션 분석")
    st.warning("📂 먼저 **종합 현황** 페이지에서 데이터를 로드해주세요.")
    st.stop()

o       = st.session_state['o']
m       = st.session_state['m']
emp_ids = st.session_state.get('emp_ids', set())

# 상품 드롭다운 = 기준표(분류별 정렬) + 실제 주문에만 있는 상품(뒤에 추가)
_op_set = {str(p).strip() for p in o['__product__'].dropna().unique()}
_ordered = load_product_list()                       # 분류 순서대로
_oset = set(_ordered)
_extras = sorted(p for p in _op_set
                 if p and p not in _oset and '#N/A' not in p and '배송비' not in p)
PRODUCTS = [p for p in _ordered if '#N/A' not in p] + _extras

o_base  = o.copy()   # 프로모션엔 임직원도 포함 (임직원 구매·임직원 전용 할인 있음)
HAS_CH  = '__channel__' in o_base.columns      # 채널 태그 존재 여부
min_date = o_base['__date__'].dropna().min().date()
max_date = o_base['__date__'].dropna().max().date()

# ══════════════════════════════════════════════════════════
st.title("📈 프로모션 분석")

# ── 프로모션 목록 & 등록 ──────────────────────────────────
promos = load_promotions()

left_col, right_col = st.columns([1, 2], gap="large")

with left_col:
    st.subheader("🗂 프로모션 목록")

    # 등록 폼
    with st.expander("➕ 새 프로모션 등록", expanded=(len(promos) == 0)):
        new_name  = st.text_input("프로모션 이름", placeholder="예) 2026 봄 기획전", key="new_promo_name")
        new_channel = st.radio("채널", ["자사몰", "사업자몰"], horizontal=True, key="new_promo_channel")
        nc1, nc2  = st.columns(2)
        new_start = nc1.date_input("시작일", value=max_date - datetime.timedelta(days=7),
                                   min_value=min_date, key="new_promo_start")
        new_end   = nc2.date_input("종료일", value=max_date,
                                   min_value=min_date, key="new_promo_end")
        new_memo  = st.text_input("메모 (선택)", placeholder="예) 네이버 스마트스토어 할인쿠폰", key="new_promo_memo")
        _emp_only = st.checkbox("🧑‍💼 임직원 전용 이벤트 (임직원 구매만 집계 · 구매액 순위 표시)", key="new_emp_only")

        _use_gift = st.checkbox("🎁 사은품 (가격별 차등) 추가", key="new_use_gift")
        _reg_tiers = []
        if _use_gift:
            st.caption("금액↑ → 사은품. 표 아래 **＋** 로 행을 추가하세요.")
            _rged = st.data_editor(
                pd.DataFrame({'amount': pd.Series(dtype='float64'), 'gift': pd.Series(dtype='object')}),
                num_rows="dynamic", hide_index=True, width='stretch', key="new_gt_ed",
                column_config={
                    "amount": st.column_config.NumberColumn("금액(원) 이상", min_value=0, step=10000, format="%d"),
                    "gift":   st.column_config.SelectboxColumn("사은품", options=PRODUCTS, width="medium"),
                })
            _reg_tiers = sorted(
                [{"amount": int(r['amount']), "gift": r['gift']}
                 for _, r in _rged.iterrows()
                 if pd.notna(r.get('amount')) and float(r.get('amount') or 0) > 0 and r.get('gift')],
                key=lambda t: t['amount'])

        _use_disc = st.checkbox("💸 할인 상품 추가", key="new_use_disc")
        _reg_disc = []
        if _use_disc:
            st.caption("할인 상품 + 할인율(%). 표 아래 **＋** 로 행을 추가하세요.")
            _rded = st.data_editor(
                pd.DataFrame({'product': pd.Series(dtype='object'), 'rate': pd.Series(dtype='float64')}),
                num_rows="dynamic", hide_index=True, width='stretch', key="new_disc_ed",
                column_config={
                    "product": st.column_config.SelectboxColumn("상품", options=PRODUCTS, width="large"),
                    "rate":    st.column_config.NumberColumn("할인율(%)", min_value=0, max_value=100, step=5, format="%d"),
                })
            _reg_disc = [{"product": r['product'], "rate": int(r['rate'])}
                         for _, r in _rded.iterrows()
                         if r.get('product') and pd.notna(r.get('rate')) and float(r.get('rate') or 0) > 0]

        if st.button("✅ 등록하기", width='stretch', type="primary"):
            if not new_name.strip():
                st.error("프로모션 이름을 입력해주세요.")
            elif new_start >= new_end:
                st.error("종료일이 시작일보다 늦어야 합니다.")
            else:
                _reg_tiers.sort(key=lambda t: t['amount'])
                promos.append({
                    "id":                f"{new_name}_{new_start}",
                    "name":              new_name.strip(),
                    "channel":           new_channel,
                    "employee_only":     _emp_only,
                    "start":             str(new_start),
                    "end":               str(new_end),
                    "memo":              new_memo.strip(),
                    "gift_tiers":        _reg_tiers,
                    "discount_products": _reg_disc,
                })
                save_promotions(promos)
                st.success(f"'{new_name}' 등록 완료!")
                st.rerun()

    # 등록된 프로모션 목록
    if not promos:
        st.info("등록된 프로모션이 없습니다.\n위에서 먼저 등록해주세요.")
        st.stop()

    # 시작일 최신순 정렬
    promos = sorted(promos, key=lambda p: p['start'], reverse=True)

    today = datetime.date.today()
    def get_status(p):
        s = datetime.date.fromisoformat(p['start'])
        e = datetime.date.fromisoformat(p['end'])
        if s <= today <= e:   return 'ongoing'
        elif today < s:       return 'upcoming'
        else:                 return 'done'

    def promo_label(p):
        s = datetime.date.fromisoformat(p['start'])
        e = datetime.date.fromisoformat(p['end'])
        status = get_status(p)
        if status == 'ongoing':
            badge = "(🔵 진행중)"
        elif status == 'upcoming':
            badge = "(⚫ 예  정)"
        else:
            badge = "(✅ 완  료)"
        date_str = f"{s.strftime('%y.%m.%d')} ~ {e.strftime('%y.%m.%d')}"
        ch = p.get('channel', '')
        ch_tag = f"[{ch}] " if ch else ""
        return f"{badge}  {ch_tag}{p['name']}  {date_str}"

    st.markdown("""
    <style>
    div[data-testid="stRadio"] label {
        font-size: 0.93rem !important;
        padding: 7px 4px !important;
        line-height: 1.6 !important;
    }
    div[data-testid="stRadio"] > label:first-child {
        font-size: 0.98rem !important;
        font-weight: 600 !important;
        margin-bottom: 6px;
    }
    div[data-testid="stRadio"] [data-testid="stMarkdownContainer"] p {
        font-size: 0.93rem !important;
        line-height: 1.6 !important;
    }
    </style>
    """, unsafe_allow_html=True)

    selected_idx = st.radio("분석할 프로모션 선택", range(len(promos)),
                            format_func=lambda i: promo_label(promos[i]),
                            key="selected_promo_idx")

    components.html("""
    <script>
    (function applyColors() {
        try {
            var pdoc = window.parent.document;
            var labels = pdoc.querySelectorAll('[data-testid="stRadio"] label');
            labels.forEach(function(label) {
                var text = label.innerText || label.textContent || '';
                if (text.includes('진행중')) {
                    label.style.color = '#2563eb';
                    label.style.fontWeight = '700';
                }
            });
        } catch(e) {}
        setTimeout(applyColors, 400);
    })();
    </script>
    """, height=0)

    # 선택된 프로모션 삭제
    if st.button("🗑 선택 프로모션 삭제", width='stretch'):
        del promos[selected_idx]
        save_promotions(promos)
        st.rerun()

# ── 선택된 프로모션 분석 ──────────────────────────────────
with right_col:
    sel = promos[selected_idx]
    # 이 프로모션의 채널 주문만으로 분석 (등록 시 정한 채널)
    promo_ch = sel.get('channel')
    if promo_ch and HAS_CH:
        o_base = o_base[o_base['__channel__'] == promo_ch]
    is_emp = bool(sel.get('employee_only'))
    if is_emp:                                   # 임직원 전용 이벤트 → 임직원 구매만 집계
        o_base = o_base[o_base['__id__'].astype(str).isin(set(str(x) for x in emp_ids))]
    promo_start_ts = pd.Timestamp(sel["start"])
    promo_end_ts   = pd.Timestamp(sel["end"]) + pd.Timedelta(hours=23, minutes=59, seconds=59)
    promo_days     = (pd.Timestamp(sel["end"]) - pd.Timestamp(sel["start"])).days + 1
    before_start   = promo_start_ts - pd.Timedelta(days=promo_days)
    before_end     = promo_start_ts - pd.Timedelta(seconds=1)
    after_start    = promo_end_ts   + pd.Timedelta(seconds=1)
    after_end      = after_start    + pd.Timedelta(days=promo_days)

    o_before = o_base[(o_base['__date__'] >= before_start) & (o_base['__date__'] <= before_end)]
    o_promo  = o_base[(o_base['__date__'] >= promo_start_ts) & (o_base['__date__'] <= promo_end_ts)]
    o_after  = o_base[(o_base['__date__'] >= after_start)   & (o_base['__date__'] <= after_end)]

    sel_start_d = datetime.date.fromisoformat(sel["start"])
    sel_end_d   = datetime.date.fromisoformat(sel["end"])
    today       = datetime.date.today()
    if sel_start_d <= today <= sel_end_d:
        status_badge = " 🟢 진행중"
    elif today < sel_start_d:
        status_badge = " 🔵 예정"
    else:
        status_badge = " ✅ 완료"

    st.subheader(f"📌 {sel['name']}{status_badge}")
    st.caption(
        (f"🏬 {promo_ch}  ·  " if promo_ch else "")
        + f"{sel['start']} ~ {sel['end']}  ({promo_days}일)"
        + (f"  |  {sel['memo']}" if sel.get('memo') else "")
    )
    st.caption(f"비교 기간 — 이전: {before_start.date()} ~ {before_end.date()} / 이후: {after_start.date()} ~ {after_end.date()}")
    _emp_tgl = st.checkbox("🧑‍💼 임직원 전용 이벤트로 분석 (임직원 구매만 집계 · 구매액 순위)",
                           value=is_emp, key=f"emp_only_tgl_{sel.get('id', '')}")
    if _emp_tgl != is_emp:
        promos[selected_idx]['employee_only'] = _emp_tgl
        save_promotions(promos)
        st.rerun()
    st.divider()

    # ── 전·중·후 매출 ─────────────────────────────────────
    rev_before = int(o_before['__pay__'].sum())
    rev_promo  = int(o_promo['__pay__'].sum())
    rev_after  = int(o_after['__pay__'].sum())
    ord_before = int(o_before['__order_no__'].nunique())
    ord_promo  = int(o_promo['__order_no__'].nunique())
    ord_after  = int(o_after['__order_no__'].nunique())

    is_ongoing  = sel_start_d <= today <= sel_end_d
    is_upcoming = today < sel_start_d

    if is_upcoming:
        # 예정 프로모션
        mc1, mc2 = st.columns(2)
        mc1.markdown(metric_c("프로모션 이전", f"{rev_before:,}원",
                              f"주문 {ord_before:,}건", neutral=True), unsafe_allow_html=True)
        mc2.markdown(metric_c("프로모션 기간", "아직 시작 전", muted=True), unsafe_allow_html=True)
        st.info("🔵 아직 시작되지 않은 프로모션입니다.")
    elif is_ongoing:
        # 진행중
        mc1, mc2 = st.columns(2)
        mc1.markdown(metric_c("프로모션 이전", f"{rev_before:,}원",
                              f"주문 {ord_before:,}건", neutral=True), unsafe_allow_html=True)
        mc2.markdown(metric_c("프로모션 기간 (현재까지)", f"{rev_promo:,}원",
                              f"{abs(rev_promo-rev_before):,}원  ·  주문 {ord_promo:,}건",
                              is_up=(rev_promo >= rev_before)), unsafe_allow_html=True)
        fig_rev = px.bar(
            pd.DataFrame({'구간': ['이전', '진행중'],
                          '매출': [rev_before, rev_promo]}),
            x='구간', y='매출', color='구간', text='매출',
            color_discrete_map={'이전': '#94a3b8', '진행중': '#7B2FBE'},
            height=240,
        )
        fig_rev.update_traces(texttemplate='%{text:,}원', textposition='outside')
        fig_rev.update_layout(showlegend=False, plot_bgcolor='white', paper_bgcolor='white',
                              yaxis=dict(showgrid=True, gridcolor='#f0f0f0', title=''),
                              xaxis=dict(title=''), margin=dict(t=40, b=0))
        st.plotly_chart(fig_rev, width='stretch')
        st.markdown('<div class="insight-box insight-warn">🟢 <b>진행중인 프로모션입니다.</b> '
                    '이후 매출 비교는 종료 후 확인할 수 있습니다.</div>', unsafe_allow_html=True)
    else:
        # 완료
        mc1, mc2, mc3 = st.columns(3)
        mc1.markdown(metric_c("프로모션 이전", f"{rev_before:,}원",
                              f"주문 {ord_before:,}건", neutral=True), unsafe_allow_html=True)
        mc2.markdown(metric_c("프로모션 기간", f"{rev_promo:,}원",
                              f"{abs(rev_promo-rev_before):,}원  ·  주문 {ord_promo:,}건",
                              is_up=(rev_promo >= rev_before)), unsafe_allow_html=True)
        mc3.markdown(metric_c("프로모션 이후", f"{rev_after:,}원",
                              f"{abs(rev_after-rev_promo):,}원  ·  주문 {ord_after:,}건",
                              is_up=(rev_after >= rev_promo)), unsafe_allow_html=True)
        fig_rev = px.bar(
            pd.DataFrame({'구간': ['이전', '프로모션 기간', '이후'],
                          '매출': [rev_before, rev_promo, rev_after]}),
            x='구간', y='매출', color='구간', text='매출',
            color_discrete_map={'이전':'#94a3b8','프로모션 기간':'#7B2FBE','이후':'#1565C0'},
            height=240,
        )
        fig_rev.update_traces(texttemplate='%{text:,}원', textposition='outside')
        fig_rev.update_layout(showlegend=False, plot_bgcolor='white', paper_bgcolor='white',
                              yaxis=dict(showgrid=True, gridcolor='#f0f0f0', title=''),
                              xaxis=dict(title=''), margin=dict(t=40, b=0))
        st.plotly_chart(fig_rev, width='stretch')
        # 낙폭 인사이트
        if rev_promo > 0:
            drop_pct = (rev_promo - rev_after) / rev_promo * 100
            if drop_pct > 50:
                st.markdown(f'<div class="insight-box insight-bad">🔴 <b>프로모션 이후 매출이 기간 대비 {drop_pct:.0f}% 하락</b>했습니다. '
                            '프로모션 종료 후 재구매 유도 캠페인을 병행하세요.</div>', unsafe_allow_html=True)
            elif drop_pct > 20:
                st.markdown(f'<div class="insight-box insight-warn">🟡 <b>프로모션 이후 매출 {drop_pct:.0f}% 감소</b>. '
                            '이전 수준 대비 유지 여부를 확인하세요.</div>', unsafe_allow_html=True)
            else:
                st.markdown(f'<div class="insight-box insight-good">🟢 프로모션 이후에도 매출이 잘 유지되고 있습니다.</div>',
                            unsafe_allow_html=True)

    st.divider()

    # ── 참여 / 전환 ───────────────────────────────────────
    st.markdown("**🧑‍💼 임직원 참여 현황**" if is_emp else "**👤 첫구매 & 단골 전환율**")

    # 신규/재방문 판정: 전체 채널 이력 + 전화번호 매칭.
    #   사업자몰은 6월 오픈이라 자사몰 기존 고객도 첫 주문이면 신규로 잡히고,
    #   카카오/네이버 연동 회원(@k/@n)은 아이디 이전이 안 돼 사업자몰에서 새 아이디로 가입한다.
    #   → 아이디가 달라도 '같은 전화번호'가 자사몰 이력에 있으면 기존 고객(재방문)으로 본다.
    #   (이름은 동명이인 위험이 있어 전화번호로 매칭)
    import re as _re
    def _dig(x): return _re.sub(r'[^0-9]', '', str(x))
    _phc = '전화번호' if '전화번호' in o.columns else None
    o_before_all = o[o['__date__'] < promo_start_ts]   # 임직원 포함, 전체 채널 이력
    before_ids    = set(o_before_all['__id__'].astype(str))
    before_phones = (set(o_before_all[_phc].map(_dig)) - {''}) if _phc else set()

    promo_buyers = set(o_promo['__id__'].astype(str).unique())
    _ph_by_id = {}
    if _phc:
        for _id, _ph in zip(o_promo['__id__'].astype(str), o_promo[_phc].map(_dig)):
            if _ph and _id not in _ph_by_id:
                _ph_by_id[_id] = _ph
    def _is_returning(bid):
        ph = _ph_by_id.get(bid, '')
        return (bid in before_ids) or (ph != '' and ph in before_phones)
    existing_buyers = {b for b in promo_buyers if _is_returning(b)}
    new_from_promo  = promo_buyers - existing_buyers
    # 이후 재구매: 프로모션 종료 후 '전 채널·전체 기간'에서 다시 구매한 사람
    # (자사몰 프로모 뒤 임직원·단골이 사업자몰로 옮겨가 재구매하는 케이스까지 잡기 위해 채널·기간 제한 없음)
    o_after_all     = o[o['__date__'] > promo_end_ts]
    after_buyers    = set(o_after_all['__id__'].astype(str).unique())
    retained        = new_from_promo & after_buyers
    retention_rate  = (len(retained) / len(new_from_promo) * 100) if new_from_promo else 0

    if is_emp:
        _en = len(promo_buyers)
        ec1, ec2, ec3 = st.columns(3)
        ec1.metric("참여 임직원", f"{_en:,}명")
        ec2.metric("총 구매액", f"{rev_promo:,}원")
        ec3.metric("1인 평균", f"{(rev_promo // _en if _en else 0):,}원")
        st.markdown('<div class="insight-box insight-warn">🧑‍💼 <b>임직원 전용 이벤트</b> — 아래 '
                    '<b>구매액 순위</b>가 상품권 지급 순위와 연결됩니다. (신규·단골 전환 지표는 임직원에 적용하지 않습니다)</div>',
                    unsafe_allow_html=True)
    elif is_ongoing or is_upcoming:
        # 진행중/예정: 신규 유입까지만, 전환율은 아직 측정 불가
        nc1, nc2 = st.columns(2)
        nc1.metric("기간 구매자", f"{len(promo_buyers):,}명")
        nc2.metric("첫구매",   f"{len(new_from_promo):,}명",
                   f"기존 재방문 {len(existing_buyers):,}명")
        st.markdown('<div class="insight-box insight-warn">🟢 <b>진행중</b>인 프로모션입니다. '
                    '단골 전환율은 종료 후 확인할 수 있습니다.</div>', unsafe_allow_html=True)
    else:
        nc1, nc2, nc3, nc4 = st.columns(4)
        nc1.metric("기간 구매자",   f"{len(promo_buyers):,}명")
        nc2.metric("첫구매",     f"{len(new_from_promo):,}명",
                   f"기존 재방문 {len(existing_buyers):,}명")
        nc3.metric("신규→재구매",   f"{len(retained):,}명")
        nc4.metric("단골 전환율",   f"{retention_rate:.1f}%")
        if retention_rate < 20:
            st.markdown(f'<div class="insight-box insight-bad">🔴 <b>신규 고객의 {retention_rate:.1f}%만 재구매</b>했습니다. '
                        '→ 프로모션 종료 후 1~2주 내 재구매 쿠폰 발송을 검토해보세요.</div>', unsafe_allow_html=True)
        elif retention_rate < 40:
            st.markdown(f'<div class="insight-box insight-warn">🟡 <b>신규의 {retention_rate:.1f}%가 재구매</b>. '
                        '14일, 30일 리마인더 메시지로 전환율을 높일 수 있습니다.</div>', unsafe_allow_html=True)
        else:
            st.markdown(f'<div class="insight-box insight-good">🟢 <b>신규의 {retention_rate:.1f}%가 재구매</b>. '
                        '프로모션이 단골 형성으로 잘 이어지고 있습니다.</div>', unsafe_allow_html=True)

    # ── 기간 구매자 상세 목록 ─────────────────────────────
    _exp_title = (f"🏆 임직원 구매액 순위 ({len(promo_buyers):,}명)" if is_emp
                  else f"📋 기간 구매자 {len(promo_buyers):,}명 상세 보기")
    with st.expander(_exp_title):
        # 프로모션 기간 내 집계
        buyer_detail = (
            o_promo.groupby('__id__')
            .agg(
                구매금액=('__pay__', 'sum'),
                기간내주문수=('__order_no__', 'nunique'),   # 프로모션 기간 주문 건수 (한 사람이 여러 번 가능)
                기간내주문일=('__date__', 'min'),   # 프로모션 기간에 처음 산 날
            )
            .reset_index()
        )
        # 전체(상시·전 채널) 기준 실제 최근 주문일 (자사몰 프로모 후 사업자몰 재구매도 반영)
        last_all = o.groupby('__id__')['__date__'].max()
        buyer_detail['최근주문일'] = buyer_detail['__id__'].map(last_all)
        # 이름 붙이기
        m_info = m[['__id__', '__name__', '__phone__']].drop_duplicates('__id__')
        buyer_detail = buyer_detail.merge(m_info, on='__id__', how='left')
        # 날짜/금액 포맷
        buyer_detail['기간내주문일'] = pd.to_datetime(buyer_detail['기간내주문일'], errors='coerce').dt.strftime('%Y-%m-%d')
        buyer_detail['최근주문일'] = pd.to_datetime(buyer_detail['최근주문일'], errors='coerce').dt.strftime('%Y-%m-%d')
        buyer_detail['구매금액'] = buyer_detail['구매금액'].astype(int)

        if is_emp:
            # 임직원 구매액 순위 (상품권 지급 순위와 연결)
            bd = buyer_detail.sort_values('구매금액', ascending=False).reset_index(drop=True)
            bd.insert(0, '순위', range(1, len(bd) + 1))
            view = bd[['순위', '__name__', '구매금액', '기간내주문수', '기간내주문일']].rename(columns={
                '__name__': '이름', '구매금액': '구매금액(원)',
                '기간내주문수': '기간내 주문수', '기간내주문일': '기간내 주문일'})
            st.dataframe(view, width='stretch', hide_index=True)
            st.download_button("⬇️ 임직원 구매액 순위 내보내기 (CSV)",
                               view.to_csv(index=False).encode('utf-8-sig'),
                               file_name=f"임직원순위_{sel.get('id', 'promo')}.csv",
                               mime="text/csv", key="dl_emp_rank")
            st.caption("순위 = 프로모션 기간 구매액 기준 (상품권 지급 순위와 동일)")
        else:
            # 신규/재방문 구분
            buyer_detail['구분'] = buyer_detail['__id__'].apply(
                lambda x: '신규' if x in new_from_promo else '재방문')
            buyer_detail['이후재구매'] = buyer_detail['__id__'].apply(
                lambda x: '✅' if x in after_buyers else '—')
            show_cols = {
                '__name__': '이름',
                '구분': '구분',
                '구매금액': '구매금액(원)',
                '기간내주문수': '기간내 주문수',
                '기간내주문일': '기간내 주문일',
                '최근주문일': '최근 주문일',
                '이후재구매': '이후재구매',
            }
            df_show = buyer_detail[list(show_cols.keys())].rename(columns=show_cols)
            df_show = df_show.sort_values('구매금액(원)', ascending=False).reset_index(drop=True)

            def _row_style(row):
                if (row['구분'] == '신규') and (row['이후재구매'] == '✅'):
                    return ['background-color: #dcfce7'] * len(row)
                return [''] * len(row)
            st.dataframe(df_show.style.apply(_row_style, axis=1), width='stretch', hide_index=True)
            st.caption("🟩 연녹색 = 신규 → 단골 전환 (이번에 처음 산 고객이 프로모션 후 다시 옴)")

    st.divider()

    # ── 🎁 사은품 (가격별 차등) 설정 + 지급 분석 ────────────────
    _has_tiers = bool(sel.get('gift_tiers'))
    st.markdown("**🎁 사은품 (가격별 차등)**")
    _gift_exp_label = "⚙️ 사은품 조건 수정" if _has_tiers else "➕ 사은품 조건 등록하기  ·  아직 미등록"
    with st.expander(_gift_exp_label, expanded=False):
        st.caption("금액↑ → 사은품. 충족 단계 중 '가장 높은 금액' 1개만 지급. 표 아래 **＋** 로 행 추가/삭제.")
        _gift_opts = list(PRODUCTS)
        for _t in (sel.get('gift_tiers') or []):    # 기존 자유입력 값 보존
            if _t.get('gift') and _t['gift'] not in _gift_opts:
                _gift_opts.append(_t['gift'])
        _gdf = pd.DataFrame(sel.get('gift_tiers') or [], columns=['amount', 'gift'])
        _ged = st.data_editor(
            _gdf, num_rows="dynamic", hide_index=True, width='stretch', key=f"gt_ed_{sel['id']}",
            column_config={
                "amount": st.column_config.NumberColumn("금액(원) 이상", min_value=0, step=10000, format="%d"),
                "gift":   st.column_config.SelectboxColumn("사은품", options=_gift_opts, width="medium"),
            })
        if st.button("💾 사은품 조건 저장", key=f"gt_save_{sel['id']}"):
            _new = [{"amount": int(r['amount']), "gift": r['gift']}
                    for _, r in _ged.iterrows()
                    if pd.notna(r.get('amount')) and float(r.get('amount') or 0) > 0 and r.get('gift')]
            _new.sort(key=lambda t: t['amount'])
            for _p in promos:
                if _p['id'] == sel['id']:
                    _p['gift_tiers'] = _new
            save_promotions(promos)
            st.success("저장됐습니다.")
            st.rerun()

    _tiers = sorted(sel.get('gift_tiers', []), key=lambda t: t['amount'])
    if _tiers:
        _order_pay = o_promo.groupby('__order_no__')['__pay__'].sum()
        def _assign_gift(total):
            g = None
            for t in _tiers:                 # 금액 오름차순 → 마지막 충족 = 최고가
                if total >= t['amount']:
                    g = t['gift']
            return g
        _assigned = _order_pay.apply(_assign_gift)
        _qual = _assigned.dropna()
        gm1, gm2, gm3 = st.columns(3)
        gm1.metric("기간 전체 주문", f"{len(_order_pay):,}건")
        gm2.metric("🎁 사은품 대상", f"{len(_qual):,}건")
        gm3.metric("미대상 주문", f"{len(_order_pay) - len(_qual):,}건")
        _rows = []
        for t in sorted(_tiers, key=lambda x: -x['amount']):    # 높은 금액부터
            cnt = int((_assigned == t['gift']).sum())
            _rows.append({"조건": f"{t['amount']:,}원 이상", "사은품": t['gift'],
                          "대상 주문": f"{cnt}건", "지급 수량": cnt})
        st.dataframe(pd.DataFrame(_rows), hide_index=True, width='stretch',
                     column_config={'지급 수량': st.column_config.NumberColumn('지급 수량(개)', format="%d")})
    else:
        st.caption("👆 위 **➕ 사은품 조건 등록하기**에서 '금액↑ → 사은품'을 입력하면 지급 수량이 자동 집계돼요.")

    st.divider()

    # ── 💸 할인 상품 (할인율 + 프로모 전 대비 판매 증감) ────────
    _has_disc = bool(sel.get('discount_products'))
    st.markdown("**💸 할인 상품**")
    _disc_label = "⚙️ 할인 상품 수정" if _has_disc else "➕ 할인 상품 등록하기  ·  아직 미등록"
    with st.expander(_disc_label, expanded=False):
        st.caption("할인 상품 + 할인율(%). 표 아래 **＋** 로 행 추가/삭제. 프로모 전 동일기간 대비 판매 증감을 분석해요.")
        _disc_opts = list(PRODUCTS)
        for _d in (sel.get('discount_products') or []):
            if _d.get('product') and _d['product'] not in _disc_opts:
                _disc_opts.append(_d['product'])
        _ddf = pd.DataFrame(sel.get('discount_products') or [], columns=['product', 'rate'])
        _ded = st.data_editor(
            _ddf, num_rows="dynamic", hide_index=True, width='stretch', key=f"disc_ed_{sel['id']}",
            column_config={
                "product": st.column_config.SelectboxColumn("상품", options=_disc_opts, width="large"),
                "rate":    st.column_config.NumberColumn("할인율(%)", min_value=0, max_value=100, step=5, format="%d"),
            })
        if st.button("💾 할인 상품 저장", key=f"disc_save_{sel['id']}"):
            _newd = [{"product": r['product'], "rate": int(r['rate'])}
                     for _, r in _ded.iterrows()
                     if r.get('product') and pd.notna(r.get('rate')) and float(r.get('rate') or 0) > 0]
            for _p in promos:
                if _p['id'] == sel['id']:
                    _p['discount_products'] = _newd
            save_promotions(promos)
            st.success("저장됐습니다.")
            st.rerun()

    _disc = sel.get('discount_products', [])
    if _disc:
        def _pstat(df, prod):
            sub = df[df['__product__'] == prod]
            return int(sub['__qty__'].sum()), int(sub['__pay__'].sum())
        _drows = []
        _tb = _tp = 0
        for d in _disc:
            bq, _ = _pstat(o_before, d['product'])
            pq, _ = _pstat(o_promo, d['product'])
            _tb += bq; _tp += pq
            chg = (pq - bq) / bq * 100 if bq else (100.0 if pq else 0.0)
            _drows.append({"상품": d['product'].replace('브루젠 ', ''), "할인율": f"{d['rate']}%",
                           "전 수량": bq, "중 수량": pq, "증감": f"{pq - bq:+d}개 ({chg:+.0f}%)"})
        st.caption(f"비교: 프로모 전 {before_start.date()}~{before_end.date()}  vs  기간 {sel['start']}~{sel['end']}")
        st.dataframe(pd.DataFrame(_drows), hide_index=True, width='stretch')
        if _tb or _tp:
            _ov = (_tp - _tb) / _tb * 100 if _tb else 100.0
            _cls = 'insight-good' if _ov >= 0 else 'insight-bad'
            _ar = '▲' if _ov >= 0 else '▼'
            _tail = "할인 효과가 있었어요." if _ov >= 0 else "기대만큼 안 늘었어요. 노출·홍보를 점검해보세요."
            st.markdown(f'<div class="insight-box {_cls}">💸 할인 상품 판매량이 프로모 전 대비 '
                        f'<b>{_ar} {abs(_ov):.0f}%</b> ({_tb}개 → {_tp}개). {_tail}</div>',
                        unsafe_allow_html=True)
    else:
        st.caption("👆 위 **➕ 할인 상품 등록하기**에서 상품·할인율을 등록하면 프로모 전 대비 판매 증감이 자동 분석돼요.")

    st.divider()

    # ── 담당자 의견 ───────────────────────────────────────────
    st.markdown("**📝 담당자 의견**")
    memo_key = f"memo_{sel['id']}"
    saved_memo = st.session_state.get(memo_key, sel.get('analysis_memo', ''))
    new_memo_text = st.text_area(
        "이 프로모션에 대한 의견이나 개선점을 기록하세요.",
        value=saved_memo, height=130, key=f"textarea_{sel['id']}"
    )
    if st.button("💾 의견 저장", key=f"save_memo_{sel['id']}"):
        st.session_state[memo_key] = new_memo_text
        for p in promos:
            if p['id'] == sel['id']:
                p['analysis_memo'] = new_memo_text
        save_promotions(promos)
        st.success("저장됐습니다.")
