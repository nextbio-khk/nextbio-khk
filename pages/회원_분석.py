"""브루젠 회원 분석 페이지 (RFM 그룹 분류 · TOP 고액 · 이탈 위기)
본문 로직은 app_streamlit.render_member_analysis() 재사용.
"""
import os
import datetime
import streamlit as st
import app_streamlit as core

core._page_setup("회원 분석 | 브루젠")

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
    st.title("🧩 회원 분석")
    st.warning("📂 먼저 **종합 현황** 페이지에서 데이터를 로드해주세요.")
    st.stop()

st.title("🧩 회원 분석")
core.render_member_analysis()
