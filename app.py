import streamlit as st
st.set_page_config(page_title="KaradMMU", page_icon="📮", layout="wide")
pg = st.navigation([
    st.Page("pages/daily.py", title="Daily Report", icon="📅", default=True),
    st.Page("pages/idc.py", title="IDC Report", icon="📮"),
    st.Page("pages/office_dpr.py", title="Office DPR", icon="🏢"),
    st.Page("pages/comparative.py", title="Comparative Report", icon="📊"),
    st.Page("pages/idc_comparative.py", title="IDC Comparative", icon="📈"),
])
pg.run()
