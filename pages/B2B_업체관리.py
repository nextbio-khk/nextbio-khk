"""브루젠 CRM — B2B 업체(사업자 회원) 관리.
본문 로직은 app_streamlit.render_b2b_accounts() 재사용.
"""
import os
import datetime
import streamlit as st
import app_streamlit as core

core._page_setup("B2B 업체관리 | 브루젠")

with st.sidebar:
    st.markdown("## 브루젠 분석")
    st.divider()
    core.sidebar_menu()
    st.divider()
    fp = st.session_state.get('_fp', '')
    if fp and os.path.exists(fp):
        mtime = os.path.getmtime(fp)
        st.caption(f"파일 수정: {datetime.datetime.fromtimestamp(mtime).strftime('%Y-%m-%d %H:%M')}")
    st.caption("← 종합 현황에서 데이터 로드 후 사용")

if 'o' not in st.session_state or 'm' not in st.session_state:
    st.title("🏢 B2B 업체관리")
    st.warning("📂 먼저 **종합 현황** 페이지에서 데이터를 로드해주세요.")
    st.stop()

st.title("🏢 B2B 업체관리")
st.caption("사업자 거래처 전용 화면 — 발주 끊긴 거래처 경보와 업체별 발주 추이를 관리하세요.")
core.render_b2b_accounts()
