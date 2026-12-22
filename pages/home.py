import streamlit as st

st.markdown("""<style>
.block-container{max-width:1260px;padding-top:1.55rem;padding-bottom:3rem}
.hero-vaarst{background:linear-gradient(115deg,#112a4b,#1a4c85 65%,#226aa2);color:white;padding:2.2rem 2.4rem;border-radius:20px;margin-bottom:1.5rem}
.hero-vaarst h1{color:#fff!important;font-size:2.2rem;margin:0 0 .45rem}
.hero-vaarst p{color:#dcecff;line-height:1.55;font-size:1.05rem;margin:0}
.study-box{background:rgba(110,145,180,.07);border:1px solid rgba(115,135,160,.25);border-radius:14px;padding:1.1rem 1.25rem;min-height:145px}
.study-box h4{margin:0 0 .4rem}
</style>""",unsafe_allow_html=True)
st.markdown('''<div class="hero-vaarst"><h1>🏗️ Vaarst Construction Equipment Productivity Platform</h1><p>Monitoring earthmoving productivity with IoT machine telemetry, GPS geofencing and UAV survey measurements — a case study of the Vaarst sewer project in Denmark.</p></div>''',unsafe_allow_html=True)

st.subheader("About the research")
st.write("""This platform supports the master's thesis **Evaluating Earthmoving Productivity Through IoT Telemetry and UAV Volume Measurement: A Case Study of the Vaarst Sewer Project**. The study examines how sensor-derived equipment operation, geofenced vehicle journeys, and UAV measurements can be combined to evaluate earthmoving performance and identify periods that may affect productivity.""")

c1,c2,c3=st.columns(3)
with c1:
    st.markdown('<div class="study-box"><h4>📍 Study location</h4>Vaarst, Aalborg Municipality, Denmark<br><small>Separatkloakering Vaarst (Etape 1)</small></div>',unsafe_allow_html=True)
with c2:
    st.markdown('<div class="study-box"><h4>📅 Telemetry study period</h4>17 September – 5 November 2026<br><small>Machine records analyzed by date and exact timestamp</small></div>',unsafe_allow_html=True)
with c3:
    st.markdown('<div class="study-box"><h4>🛰️ UAV survey</h4>5 November 2026<br><small>Drone photogrammetry and stockpile-volume estimation</small></div>',unsafe_allow_html=True)

st.markdown('### Select an equipment analyzer')
left,right=st.columns(2,gap="large")
with left:
    st.markdown('#### 🚜 Volvo ECR235EL · Excavator')
    st.write('Upload excavator telemetry, identify **Working, Idle, Off and Uncertain** operating states, inspect daily state-time results, and evaluate excavation progress and time-based productivity.')
    if st.button('Open Volvo analyzer',use_container_width=True,type='primary'):
        st.switch_page('pages/volvo.py')
with right:
    st.markdown('#### 🚛 Hydrema 912FS · Dumper')
    st.write('Upload Hydrema telemetry and KML/KMZ zones, review **hauling cycles**, classify **Working, Stationary, Engine Off and Machine Off**, and calculate UAV-volume-based productivity.')
    if st.button('Open Hydrema analyzer',use_container_width=True,type='primary'):
        st.switch_page('pages/hydrema.py')

st.divider()
st.subheader('How the platform works')
st.write('**1. Upload machine data** → **2. Choose study date or period** → **3. Run analysis** → **4. Review time, cycles and productivity** → **5. Download Excel reports**.')
st.info('**Methodological note:** Machine-state categories and productivity denominators differ by equipment and are defined inside each analyzer. Hydrema Machine Off denotes assumed status during missing IoT data, not a confirmed physical shutdown. An audited 188-cycle reference is available for the matching Vaarst dataset; the independent Hydrema candidate detector has not yet been validated to reproduce all 188 events.')
st.caption('Research prototype for academic analysis · Aarhus University MSc Construction Project Management · Figures depend on input quality, defined rules, and study-period alignment.')
