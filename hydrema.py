"""Hydrema 912FS | Vaarst thesis prototype. Run: streamlit run app.py"""
from pathlib import Path
from io import BytesIO
import hashlib
import pandas as pd
import numpy as np
import streamlit as st
import altair as alt

from hydrema_core import (read_telemetry, parse_zones, assign_zones, load_verified_cycles, load_embedded_audited_cycles,
    join_verified_cycles, detect_candidate_cycles, classify_intervals, summarize_intervals,
    by_cycle_intervals, fmt_seconds, TIME_CATEGORIES)

HERE=Path(__file__).resolve().parent.parent
DATA=HERE/'hydrema_data'
st.markdown('''<style>
.block-container{max-width:1450px;padding-top:1.6rem}
[data-testid="stMetric"]{background:rgba(95,126,180,.055);border:1px solid rgba(106,128,172,.2);padding:12px 15px;border-radius:12px}
[data-testid="stMetricLabel"]{font-weight:600}
/* Keep full hour/minute/second readings visible on metric cards. */
[data-testid="stMetricValue"]{font-size:clamp(1.05rem,1.8vw,1.7rem)!important;letter-spacing:-.025em}
[data-testid="stMetricValue"] > div{white-space:nowrap!important;overflow:visible!important;text-overflow:clip!important}
[data-testid="stMetric"]{min-width:0;overflow:visible}
[data-testid="stSidebar"]{border-right:1px solid rgba(110,120,140,.18)}
.hero{padding:1.2rem 1.5rem;border-radius:15px;background:linear-gradient(112deg,#0f274b,#2259a5);color:white;margin-bottom:1.4rem}
.hero h2{color:white!important;margin:0;font-size:1.65rem}
.hero p{margin:.35rem 0 0;color:#dbe9ff}
.notice{padding:12px 16px;border-radius:10px;border:1px solid #d6bd77;background:#fff7e2;color:#583c07;margin:12px 0}
</style>''',unsafe_allow_html=True)

@st.cache_data(show_spinner=False)
def load_telemetry(blob, filename):
    if blob is None:
        f=DATA/'vaarst_telemetry.xlsx'
        if not f.exists():raise FileNotFoundError('Upload a Hydrema Excel/CSV file to begin.')
        return read_telemetry(f)
    f=BytesIO(blob);f.name=filename
    return read_telemetry(f)

@st.cache_data(show_spinner=False)
def load_zones(blob):
    if blob is None and not (DATA/'vaarst_zones.kml').exists():raise FileNotFoundError('Upload KML/KMZ zone boundaries to begin.')
    return parse_zones(blob if blob is not None else DATA/'vaarst_zones.kml')

@st.cache_data(show_spinner=False)
def load_reference(blob):
    if blob is None:
        ref=DATA/'verified_188_cycles.csv'
        return load_verified_cycles(ref) if ref.exists() else None
    return load_verified_cycles(BytesIO(blob))

@st.cache_data(show_spinner=False)
def calculate_states(df,gap):return classify_intervals(df,gap_s=gap)

def label_time(sec):
    whole=round(float(sec)); h,m=divmod(whole,3600);mm,s=divmod(m,60)
    if h:return f'{h} h {mm:02d} min' if not s else f'{h} h {mm:02d} min {s:02d} s'
    return f'{mm} min {s:02d} s'

def compact_time(sec):
    """Use a short, untruncated dashboard value, preserving seconds."""
    seconds=round(float(sec))
    hours, remainder=divmod(seconds,3600)
    minutes, seconds=divmod(remainder,60)
    if hours:
        return f'{hours}h {minutes:02d}m {seconds:02d}s'
    if minutes:
        return f'{minutes}m {seconds:02d}s'
    return f'{seconds}s'

def excel_bytes(sheets):
    """Produce downloadable multi-sheet workbook from current analysis only."""
    out=BytesIO()
    with pd.ExcelWriter(out,engine='xlsxwriter',datetime_format='yyyy-mm-dd hh:mm:ss') as writer:
        for sheet_name, frame in sheets.items():
            if frame is None:continue
            d=frame.copy()
            for col in d.columns:
                if pd.api.types.is_datetime64tz_dtype(d[col]):d[col]=d[col].dt.tz_localize(None)
                if d[col].dtype=='object':
                    d[col]=d[col].map(lambda v: v.isoformat() if hasattr(v,'isoformat') and not isinstance(v,str) else v)
            if d.empty: d=pd.DataFrame({'Information':['No matching records']})
            name=sheet_name[:31]
            d.to_excel(writer,sheet_name=name,index=False,startrow=2)
            ws=writer.sheets[name];workbook=writer.book
            header=workbook.add_format({'bold':True,'bg_color':'#173A6E','font_color':'white','border':0,'text_wrap':True,'valign':'vcenter'})
            title=workbook.add_format({'bold':True,'font_color':'#173A6E','font_size':14})
            ws.write(0,0,'HYDREMA 912FS | VAARST RESEARCH ANALYSIS',title)
            ws.set_row(2,30,header)
            for i,column in enumerate(d.columns):
                # Calculate a safe width even for nullable/empty/mixed-type columns.
                # pandas 3 can return NaN from str.len().quantile() for these cases.
                preview=d[column].head(150).tolist()
                lengths=sorted(len(str(value)) for value in preview if pd.notna(value))
                if lengths:
                    position=min(len(lengths)-1, int((len(lengths)-1)*0.8))
                    preview_width=lengths[position]+2
                else:
                    preview_width=14
                width=min(37,max(13,len(str(column))+3,preview_width))
                ws.set_column(i,i,width)
            ws.freeze_panes(3,0)
            if len(d):ws.autofilter(2,0,len(d)+2,len(d.columns)-1)
    return out.getvalue()

def summary_df(mapping):return pd.DataFrame([{'Metric':k,'Value':v} for k,v in mapping.items()])

def duration_chart(frame,label_col,value_cols,title):
    data=frame[[label_col]+value_cols].copy().melt(label_col,var_name='State',value_name='Hours')
    data['Hours']=data['Hours']/3600
    return alt.Chart(data).mark_bar().encode(x=alt.X(label_col+':N',title='Date',sort=None),y=alt.Y('Hours:Q',title='Hours'),color=alt.Color('State:N',scale=alt.Scale(domain=['Working','Stationary','Engine Off','Machine Off','Uncertain'],range=['#19966b','#e6b645','#79a9e3','#a48bd7','#e36b6b'])),tooltip=[label_col,'State',alt.Tooltip('Hours:Q',format='.2f')]).properties(title=title,height=310).interactive()

def persist_hydrema_input(widget_key):
    st.session_state['persistent_'+widget_key]=st.session_state[widget_key]
def restore_hydrema_input(widget_key):
    shadow='persistent_'+widget_key
    if widget_key not in st.session_state and shadow in st.session_state:
        st.session_state[widget_key]=st.session_state[shadow]

for persistent in ('hydrema_uav_volume','hydrema_hours_per_day','hydrema_gap_seconds','hydrema_scope'):
    restore_hydrema_input(persistent)

st.markdown('<div class="hero"><h2>🚛 Hydrema 912FS — Productivity Analyzer</h2><p>Vaarst sewer project · IoT telemetry + GPS zones + UAV volume · Cycle counting and machine states</p></div>',unsafe_allow_html=True)
with st.sidebar:
    st.header('1 · Upload and configure')
    telemetry_upload=st.file_uploader('Hydrema telemetry · Excel / CSV',key='hydrema_telemetry_upload',type=['xlsx','csv'],help='Choose your Hydrema telemetry dataset. The included thesis file is available for demonstration.')
    zone_upload=st.file_uploader('GPS zone boundaries · KML / KMZ',key='hydrema_zone_upload',type=['kml','kmz'],help='Must contain named Loading/Excavation and Dumping zone polygons.')
    volume=st.number_input('UAV-measured volume from DroneDeploy (m³)',key='hydrema_uav_volume',on_change=persist_hydrema_input,args=('hydrema_uav_volume',),min_value=0.,value=896.5,step=0.5,help='Example 896.5 m³ is from the earlier stockpile survey; change it to your measured volume. Ensure the volume covers the analyzed cycle period and material.')
    st.caption('The volume is user-entered; the website never assumes full 6.5 m³ loads when calculating UAV-based productivity.')
    st.divider()
    use_demo=st.checkbox('Use included Vaarst demonstration files where uploads are missing',value=False,key='hydrema_use_demo')
    audited_upload=st.file_uploader('Optional audited cycle register · CSV',key='hydrema_verified_upload',type=['csv'],help='The 188-cycle validated reference is automatically used for the included Vaarst telemetry; it is not applied blindly to other datasets.')
    st.subheader('Calculation settings')
    gap_seconds=st.number_input('Missing interval threshold (seconds)',key='hydrema_gap_seconds',on_change=persist_hydrema_input,args=('hydrema_gap_seconds',),min_value=30,max_value=3600,value=120,step=30)
    scheduled_daily=st.number_input('Scheduled hours per workday (30-minute break excluded)',min_value=.1,max_value=24.,value=7.0,step=.5,key='hydrema_hours_per_day',on_change=persist_hydrema_input,args=('hydrema_hours_per_day',))
    nominal_capacity=st.number_input('Nominal dumper capacity (m³/cycle) — reference only',min_value=.1,max_value=30.,value=6.5,step=.5)
    st.caption('Source priority: uploaded Excel Cycle Register → explicit audited CSV → demo register (only in demo mode) → independent GPS candidates. No automatic fallback to an old CSV for uploaded research files.')

# File uploader widgets reset when navigating between Streamlit pages.
# Retain copies under stable non-widget keys for the active session.
if telemetry_upload is not None:
    st.session_state['hydrema_telemetry_saved']=(telemetry_upload.getvalue(),telemetry_upload.name)
if zone_upload is not None:
    st.session_state['hydrema_zone_saved']=zone_upload.getvalue()
if audited_upload is not None:
    st.session_state['hydrema_audit_saved']=audited_upload.getvalue()
telemetry_bytes,telemetry_name=st.session_state.get('hydrema_telemetry_saved',(None,'vaarst_telemetry.xlsx'))
zone_bytes=st.session_state.get('hydrema_zone_saved')
audit_bytes=st.session_state.get('hydrema_audit_saved')
if telemetry_upload is None and telemetry_bytes is not None:
    st.sidebar.caption('✓ Reusing previously uploaded Hydrema telemetry')
if zone_upload is None and zone_bytes is not None:
    st.sidebar.caption('✓ Reusing previously uploaded KML/KMZ zones')
if (telemetry_bytes is None or zone_bytes is None) and not use_demo:
    st.info('Upload **one telemetry file** and **one KML/KMZ file** to begin. The DroneDeploy volume must also be entered above.')
    st.stop()

try:
    raw=load_telemetry(telemetry_bytes,telemetry_name)
    zones=load_zones(zone_bytes)
    telemetry=assign_zones(raw,zones,0.)
    # SOURCE PRIORITY (deterministic): embedded register in UPLOADED Excel >
    # explicitly uploaded CSV > optional demo register > automatic GPS candidates.
    # Never substitute an older bundled CSV when a user uploads an audit workbook.
    reference_origin=None
    embedded=load_embedded_audited_cycles(telemetry_bytes,telemetry_name)
    if embedded is not None:
        reference=embedded
        reference_origin='Uploaded Excel → Cycle Register'
    elif audit_bytes is not None:
        reference=load_reference(audit_bytes)
        reference_origin='Explicitly uploaded audited CSV'
    elif use_demo and telemetry_bytes is None and zone_bytes is None:
        reference=load_reference(None)
        if reference is not None:
            reference_origin='Bundled demonstration audited CSV (demo mode only)'
    else:
        reference=None
    verified=join_verified_cycles(telemetry,reference) if reference is not None else pd.DataFrame(columns=['Cycle','Date','Start','End','Duration (s)','Duration (min)','start_dt','end_dt','End zone'])
    source_fingerprint=hashlib.sha256(telemetry_bytes).hexdigest()[:12] if telemetry_bytes is not None else 'Bundled demonstration input'
    reference_total=len(reference) if reference is not None else 0
    reference_matched=len(verified)

except Exception as exc:
    st.error(f'Input files could not be processed: {exc}')
    st.stop()

st.subheader('2 · Choose analysis period')
dates=sorted(telemetry['date'].unique().tolist())
scope=st.radio('Select date or study period',['Whole study period','Specific date','Custom date range'],horizontal=True,key='hydrema_scope',on_change=persist_hydrema_input,args=('hydrema_scope',))
if scope=='Specific date':
    restore_hydrema_input('hydrema_selected_date')
    if st.session_state.get('hydrema_selected_date') not in dates:
        st.session_state.pop('hydrema_selected_date',None)
    choice=st.selectbox('Study date',dates,index=len(dates)-1,key='hydrema_selected_date',on_change=persist_hydrema_input,args=('hydrema_selected_date',))
    start,end=choice,choice
elif scope=='Custom date range':
    restore_hydrema_input('hydrema_selected_range')
    if 'hydrema_selected_range' in st.session_state and any(d not in dates for d in st.session_state['hydrema_selected_range']):
        st.session_state.pop('hydrema_selected_range',None)
    picked=st.select_slider('Date range',options=dates,value=(dates[0],dates[-1]),key='hydrema_selected_range',on_change=persist_hydrema_input,args=('hydrema_selected_range',))
    start,end=picked
else:start,end=dates[0],dates[-1]
selected=telemetry[(telemetry.date>=start)&(telemetry.date<=end)].copy()
st.caption(f'GPS classification: {int((selected.zone != "No GPS").sum()):,} of {len(selected):,} records have coordinate data; {int((selected.zone == "Dumping").sum()):,} in Dumping Zone for current date selection.')
verified_selected=verified[(verified.Date>=start)&(verified.Date<=end)].copy()

# Results must never survive a change of input bytes or cycle-reference source.
# Identical file contents yield the same fingerprint even on repeated uploads.
input_signature=(source_fingerprint,
                 hashlib.sha256(zone_bytes).hexdigest() if zone_bytes is not None else 'demo-zone',
                 hashlib.sha256(audit_bytes).hexdigest() if audit_bytes is not None and embedded is None else 'embedded-or-none',
                 reference_origin,reference_total,reference_matched)
if st.session_state.get('hydrema_analysis_input_signature') != input_signature:
    st.session_state['hydrema_analysis_ready']=False
    st.session_state['hydrema_analysis_input_signature']=input_signature
if st.button('▶ Analyze Hydrema',type='primary',use_container_width=True):
    st.session_state['hydrema_analysis_ready']=True
if not st.session_state.get('hydrema_analysis_ready',False):
    st.info('Choose the files, volume and study period, then select **Analyze Hydrema**.')
    st.stop()

st.caption(f'Analyzing **{start} to {end}** · {len(selected):,} readings · {selected.date.nunique()} dates · UAV input **{volume:,.2f} m³**')
with st.spinner('Calculating intervals and cycles from uploaded data…'):
    whole_intervals=calculate_states(selected,gap_seconds)
    state_daily=summarize_intervals(whole_intervals,days=sorted(selected.date.unique()))
    is_demo=(telemetry_bytes is None and zone_bytes is None and audit_bytes is None)
    if reference is not None:
        cycle_mode=reference_origin or 'Audited cycle register'
        cycles=verified_selected.copy()
    else:
        cycle_mode='Automatic GPS candidates (not audited)'
        cycles=detect_candidate_cycles(selected)
        if 'Date' not in cycles: cycles=pd.DataFrame(columns=['Cycle','Date','Start','End','Duration (s)','Duration (min)','start_dt','end_dt','End zone'])
    cycle_times,cycle_intervals=by_cycle_intervals(selected,cycles,gap_s=gap_seconds)

cycle_tab,state_tab=st.tabs(['🔁 Cycle Count Analysis','📊 Machine-State Analysis'])

with cycle_tab:
    st.header('Cycle Count Analysis')
    if cycle_mode!='Automatic GPS candidates (not audited)':
        st.success(f'Cycle source: **{cycle_mode}** · {len(cycles)} audited cycles for the selected dates · {reference_matched}/{reference_total} register boundaries match the uploaded telemetry. These are existing audited cycles, NOT independent auto-detected results.')
        st.caption(f'Telemetry file: {telemetry_name} · SHA-256 identifier: {source_fingerprint} · Register elapsed duration (selected dates): {compact_time(cycles["Duration (s)"].sum()) if len(cycles) else "0s"}')
        if embedded is not None and audit_bytes is not None:
            st.info('The Cycle Register inside the uploaded Excel takes priority. The separate CSV is intentionally ignored so an older register cannot silently override your file.')
        if reference_matched != reference_total:
            st.warning(f'Only {reference_matched} of {reference_total} audited cycle boundaries match the uploaded telemetry exactly. Unmatched records are not included. Verify you are using the corresponding audit workbook.')
    else:
        st.warning('Cycle source: **automatic GPS candidates** (not audited). No matching register was found within the uploaded Excel or explicitly supplied as CSV. Candidate counts may differ from 188. Inspect individual events before using them in the thesis.')
        st.caption(f'Telemetry file: {telemetry_name} · SHA-256 identifier: {source_fingerprint}')
    n=len(cycles)
    if n==0:
        st.error('No cycles found in the chosen date range. Check whether Specific date is selected, and verify that the uploaded GPS zones match the telemetry. If the file contains an audited cycle register, ensure it is in a sheet named Cycle Register.')
    if n:
        cycles=cycles.copy()
        cycles['Category']=np.where(cycles.get('End zone',pd.Series('',index=cycles.index)).astype(str).str.lower().isin(['p','parking']),'Parking-ending',np.where(cycles['Duration (s)']>720,'Extended-duration','Standard'))
        standard=int((cycles.Category=='Standard').sum()); extended=int((cycles.Category=='Extended-duration').sum()); parking=int((cycles.Category=='Parking-ending').sum())
        total_elapsed=float(cycles['Duration (s)'].sum());average=float(cycles['Duration (s)'].mean());median=float(cycles['Duration (s)'].median())
    else:standard=extended=parking=0;total_elapsed=average=median=0.
    a,b,c,d=st.columns(4)
    a.metric('Total completed cycles',n);b.metric('Standard cycles',standard);c.metric('Extended-duration cycles',extended);d.metric('Parking-ending cycles',parking)
    e,f,g=st.columns(3)
    e.metric('Average elapsed cycle',compact_time(average));f.metric('Median elapsed cycle',compact_time(median));g.metric('All cycle durations',compact_time(total_elapsed))
    st.caption('Extended-duration = >12 minutes, used only as a **reporting flag**, never a reason to reject a GPS-verified complete cycle. Parking-ending is a distinct category and takes precedence.')
    st.subheader('Time within completed cycles')
    cyc_sum=cycle_times[list(TIME_CATEGORIES)].sum() if not cycle_times.empty else pd.Series(0.,index=list(TIME_CATEGORIES))
    for row_start in range(0,len(TIME_CATEGORIES),3):
        keys=list(TIME_CATEGORIES)[row_start:row_start+3]
        cols=st.columns(3)
        for col,key in zip(cols,keys):
            col.metric('Cycle '+key+' Time',compact_time(cyc_sum[key]))
    st.caption('Cycle Machine Off = long missing-data intervals; short state changes are allocated 50/50 using the midpoint assumption; it is not a measured physical engine shutdown. Uncertain intervals are reported separately.')
    st.subheader('Three UAV-volume productivity calculations')
    w=cyc_sum['Working'];oper=w+cyc_sum['Stationary']+cyc_sum['Engine Off'];full=sum(cyc_sum)
    def prod(secs):return (volume/(secs/3600)) if secs>0 else None
    productivity={'Actual productivity':prod(w),'Operational productivity':prod(oper),'Total productivity':prod(full)}
    col=st.columns(3)
    for x,(name,value) in enumerate(productivity.items()):col[x].metric(name,f'{value:,.2f} m³/h' if value is not None else 'N/A')
    st.caption(f'Denominators: Actual = Working ({label_time(w)}); Operational = Working + Stationary + Engine Off ({label_time(oper)}); Total = complete cycle elapsed duration ({label_time(full)}, including Machine Off and Uncertain). Volume = {volume:,.2f} m³.')
    st.warning('Volume interpretation: a DroneDeploy stockpile measurement may not equal the volume transported by the selected cycles. Productivity is meaningful only if the material quantity and selected time period correspond.')
    st.subheader('Graphs and daily cycle counts')
    chart1,chart2=st.columns(2)
    day_counts=cycles.groupby('Date',as_index=False).agg(Cycles=('Cycle','count'),Mean_cycle_min=('Duration (min)','mean')) if n else pd.DataFrame(columns=['Date','Cycles','Mean_cycle_min'])
    day_frame=pd.DataFrame({'Date':sorted(selected.date.unique())}).merge(day_counts,on='Date',how='left').fillna({'Cycles':0})
    with chart1:
        st.markdown('**Daily completed cycle count**')
        if not day_frame.empty:st.bar_chart(day_frame.set_index('Date')['Cycles'],color='#2166bb')
    with chart2:
        st.markdown('**Cycle duration distribution**')
        if n:
            h=alt.Chart(cycles).mark_bar(color='#3f84cd').encode(x=alt.X('Duration (min):Q',bin=alt.Bin(maxbins=22),title='Elapsed cycle duration (min)'),y=alt.Y('count()',title='Number of cycles'),tooltip=['count()']).properties(height=270)
            st.altair_chart(h,use_container_width=True)
    comp1,comp2=st.columns(2)
    with comp1:
        st.markdown('**Cycle-time composition**')
        duration_data=pd.DataFrame({'State':list(TIME_CATEGORIES),'Hours':[float(cyc_sum[k])/3600 for k in TIME_CATEGORIES]})
        st.bar_chart(duration_data.set_index('State')['Hours'],color='#2780b9')
    with comp2:
        st.markdown('**Three productivity measures (m³/h)**')
        st.bar_chart(pd.DataFrame({'Metric':list(productivity),'m³/h':[v if v is not None else 0 for v in productivity.values()]}).set_index('Metric')['m³/h'],color='#198754')
    st.subheader('Daily cycle summary and detailed event register')
    day_class=(cycles.groupby(['Date','Category']).size().unstack(fill_value=0) if n else pd.DataFrame())
    if not day_class.empty:
        daily=day_frame.merge(day_class.reset_index(),on='Date',how='left').fillna(0)
    else:daily=day_frame
    st.dataframe(daily,use_container_width=True,hide_index=True)
    details=cycles[['Cycle','Date','Start','End','Duration (s)','Duration (min)','Category']+[i for i in ['End zone','Dumping','Stop confirmation','Route'] if i in cycles.columns]].copy() if n else cycles
    details=details.merge(cycle_times[['Cycle']+list(TIME_CATEGORIES)],on='Cycle',how='left') if not cycle_times.empty else details
    st.dataframe(details,use_container_width=True,hide_index=True)
    with st.expander('Rules and assumptions — cycle counting',expanded=False):
        st.markdown('''
**Cycle detection.** Start in Excavation/Loading with a stationary observation; depart with RPM > 0 and Speed > 0; record at least one Dumping-zone GPS visit; return and confirm a stationary stop at Excavation or an accepted Parking endpoint. The Hauling polygon is not compulsory. Isolated GPS anomalies require validation. Cycles longer than 12 or 20 minutes are not automatically rejected.

**Three cycle categories.** Standard = complete Excavation-ending cycle with duration ≤12 min; Extended-duration = complete Excavation-ending cycle >12 min; Parking-ending = complete accepted Parking stop regardless of duration.

**Timing.** Cycle elapsed duration is start-to-end, including stoppages. For state durations use exact adjacent timestamps. >120 s (or user-selected threshold) = Machine Off; all short state changes (Engine Off, Stationary and Working) = midpoint split; inconsistent readings = Uncertain. Stationary tipping may be incorrectly labeled Stationary because GPS speed does not measure hydraulic work.

**Productivity.** All three figures divide the user-supplied UAV-derived volume by different cycle-time denominators. They should not be equated to load-capacity-based throughput. Aerial stockpile volume and hauled material volume may not correspond.

**Audited versus automatic.** A verified Cycle Register embedded in the uploaded Excel takes precedence over all other registers; the matching start/end timestamps are checked against the uploaded telemetry. A separately uploaded CSV is considered only when the Excel has no Cycle Register. An automatic GPS candidate detector is used when neither is available. The website always states the source and does not silently substitute historical registers.
''')
    cycle_summary=summary_df({'Date selection':f'{start} — {end}','Cycle source':cycle_mode,'Telemetry SHA-256 (first 12)':source_fingerprint,'Audited register rows':reference_total,'Cycle boundaries matching telemetry':reference_matched,'Cycles':n,'Standard':standard,'Extended-duration':extended,'Parking-ending':parking,'Average cycle (min)':round(average/60,4),'Median cycle (min)':round(median/60,4),'Total elapsed cycle (hours)':round(total_elapsed/3600,6),'Cycle Working (hours)':round(w/3600,6),'Cycle Stationary (hours)':round(cyc_sum['Stationary']/3600,6),'Cycle Engine Off (hours)':round(cyc_sum['Engine Off']/3600,6),'Cycle Machine Off (hours)':round(cyc_sum['Machine Off']/3600,6),'Cycle Uncertain (hours)':round(cyc_sum['Uncertain']/3600,6),'UAV input volume (m³)':volume,**{k+' (m³/h)':v for k,v in productivity.items()}})
    rules=pd.DataFrame({'Rule':['Cycle start','Departure','Dumping zone','Cycle return','Stop confirmation','Extended-duration label','Machine Off','Actual productivity','Operational productivity','Total productivity','UAV volume caution'], 'Definition':['Stationary stop at Excavation / Loading','RPM > 0, speed > 0 moving away','At least one valid GPS reading inside Dumping polygon','Return to Excavation or accepted Parking','Consecutive stationary GPS point within 10 m','Duration >12 min; reporting only, not rejection','Long missing-data interval >2 min only (assumed Machine Off); short state changes use midpoint','Volume / cycle Working hours','Volume / (Working + Stationary + Engine Off) hours','Volume / elapsed cycle hours including Machine Off and Uncertain','Stockpile volume may not equal transported material']})
    st.download_button('⬇ Download Cycle Count Excel Report (.xlsx)',excel_bytes({'Cycle Summary':cycle_summary,'Daily Cycle Counts':daily,'Detailed Cycles':details,'Cycle State Intervals':cycle_intervals,'Rules and Assumptions':rules}),file_name='Hydrema_Cycle_Count_Analysis.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',use_container_width=True)

with state_tab:
    st.header('Machine-State Analysis')
    st.info('**ANALYSIS SCOPE: ALL HYDREMA TELEMETRY** in the selected date/study period, including readings **outside the completed cycles**. The previously uploaded file is reused automatically.')
    st.warning('**Machine Off is assumed, not observed:** intervals with gaps over the configured threshold are assigned to Machine Off. Short state transitions are split equally between the recorded endpoint states. It does NOT prove the physical machine was switched off.')
    state_sum=state_daily[list(TIME_CATEGORIES)].sum()
    statekeys=['Working','Stationary','Engine Off','Machine Off']
    for row_start in range(0,len(statekeys),2):
        statecols=st.columns(2)
        for col,key in zip(statecols,statekeys[row_start:row_start+2]):
            col.metric(key+' Time',compact_time(state_sum[key]))
    uncertain=float(state_sum['Uncertain']);total_four=sum(state_sum[k] for k in ['Working','Stationary','Engine Off','Machine Off']);total_all=float(state_sum.sum())
    vat=float(state_sum['Working']);nvat=float(state_sum['Stationary']+state_sum['Engine Off']);engine_on=vat+float(state_sum['Stationary']);operational=vat+nvat
    st.info('**Midpoint assumption:** For two consecutive different observed states separated by ≤120 seconds (or your selected threshold), half the interval is assigned to each state. Longer gaps are **Machine Off (assumed)**. Overnight intervals are excluded.')
    st.subheader('Time summary')
    r1=st.columns(3)
    r1[0].metric('Engine-On Hours',compact_time(engine_on));r1[1].metric('Operational Hours',compact_time(operational));r1[2].metric('Total Classified Time',compact_time(total_four))
    st.metric('Uncertain (separate)',compact_time(uncertain))
    st.caption(f'Entire analyzed telemetry span, including Uncertain = {label_time(total_all)}. Total Classified Time excludes Uncertain. Machine Off is excluded from VAT and NVAT.')
    st.subheader('Key Performance Indicators')
    assumed_days=28 if scope=='Whole study period' else (1 if scope=='Specific date' else sum(d.weekday()<5 for d in pd.date_range(start,end,freq='D')))
    schedule_key='hydrema_scheduled_days_'+str(scope)+'_'+str(start)+'_'+str(end)
    restore_hydrema_input(schedule_key)
    scheduled_days=st.number_input('Scheduled workdays within selected period (editable)',min_value=1,max_value=500,value=max(1,int(assumed_days)),step=1,key=schedule_key,on_change=persist_hydrema_input,args=(schedule_key,))
    schedule_hours=scheduled_days*scheduled_daily
    utilization=(operational/3600/schedule_hours*100) if schedule_hours else 0.
    vat_ratio=(vat/(vat+nvat)*100) if vat+nvat else 0.
    st.metric('Utilization Ratio',f'{utilization:.2f}%')
    st.caption(f'Utilization = Operational Hours ÷ ({scheduled_days} selected scheduled days × {scheduled_daily:g} h/day). Verify scheduled days against the site programme; 30-minute breaks excluded.')
    st.subheader('Visualizations and daily breakdown')
    left,right=st.columns(2)
    with left:
        st.markdown('**Machine-state durations across all data**')
        st.bar_chart(pd.DataFrame({'State':list(TIME_CATEGORIES),'Hours':[float(state_sum[k])/3600 for k in TIME_CATEGORIES]}).set_index('State')['Hours'],color='#2a6dab')
    with right:
        st.markdown('**Engine-On Time Composition**')
        if engine_on>0:
            pie=pd.DataFrame({'State':['Working','Stationary'],'Hours':[vat/3600,float(state_sum['Stationary'])/3600]})
            st.altair_chart(alt.Chart(pie).mark_arc(innerRadius=60).encode(theta='Hours:Q',color=alt.Color('State:N',scale=alt.Scale(domain=['Working','Stationary'],range=['#19966b','#e6b645'])),tooltip=['State','Hours']).properties(height=310),use_container_width=True)
    if not state_daily.empty:
        st.altair_chart(duration_chart(state_daily,'date',list(TIME_CATEGORIES),'Daily machine-state durations'),use_container_width=True)
        chart_daily=state_daily[['date','VAT','NVAT']].copy()
        # VAT/NVAT ratio panels removed from the visible interface by thesis choice.
        show=state_daily.copy()
        for k in list(TIME_CATEGORIES)+['Total','VAT','NVAT','Engine running','Classified machine time']:
            show[k+' (hh:mm:ss)']=show[k].map(fmt_seconds)
        st.dataframe(show[['date']+[k+' (hh:mm:ss)' for k in list(TIME_CATEGORIES)+['Total','VAT','NVAT']]],hide_index=True,use_container_width=True)
    with st.expander('Rules and assumptions — machine-state analysis'):
        st.markdown('''**Engine Off:** RPM = 0 and speed = 0. **Stationary:** RPM > 0 and speed = 0. **Working:** RPM > 0 and speed > 0. **Uncertain:** inconsistent sensor combinations such as RPM = 0, speed > 0.

**Machine Off:** an inferred label for intervals with no reliable readings, for timestamp gaps longer than the configured gap threshold. All short state transitions (including Engine Off ↔ Working and Engine Off ↔ Stationary) are split 50/50 between the endpoint states. We do not conclude the physical machine was switched off. This midpoint assumption applies only to intervals up to the configured threshold (default 120 seconds). Daily calculations do not include overnight gaps.

**Total VAT = Working. Total NVAT = Stationary + Engine Off (Machine Off excluded). Engine-On = Working + Stationary. Operational = Working + Stationary + Engine Off. Total Classified = those three + Machine Off. Uncertain remains separate.**

**Utilization Ratio = Operational / scheduled hours ×100** (user-defined research metric including Engine Off). These proxies may not identify stationary hydraulic tipping operations.''')
    state_summary=summary_df({'Period':f'{start} — {end}','Readings':len(selected),'Working (seconds)':vat,'Stationary (seconds)':float(state_sum['Stationary']),'Engine Off (seconds)':float(state_sum['Engine Off']),'Machine Off (seconds)':float(state_sum['Machine Off']),'Uncertain (seconds)':uncertain,'Engine-On (hours)':engine_on/3600,'Operational (hours)':operational/3600,'Total Classified (hours)':total_four/3600,'Total including Uncertain (hours)':total_all/3600,'VAT (hours)':vat/3600,'NVAT (hours)':nvat/3600,'Scheduled days':scheduled_days,'Hours per scheduled day':scheduled_daily,'Utilization Ratio (%)':utilization,'VAT Ratio (%)':vat_ratio})
    detailed=selected[['date','time','timestamp','rpm','speed_used','state','zone']+[col for col in ['engine_load','lat','lon'] if col in selected.columns]].copy()
    detailed['State reason']=np.select([(detailed.rpm==0)&(detailed.speed_used==0),(detailed.rpm>0)&(detailed.speed_used==0),(detailed.rpm>0)&(detailed.speed_used>0)],['RPM = 0 and Speed = 0','RPM > 0 and Speed = 0','RPM > 0 and Speed > 0'],default='Inconsistent or missing RPM/Speed')
    rules_states=pd.DataFrame({'State / KPI':['Engine Off','Stationary','Working','Machine Off','Uncertain','VAT','NVAT','Engine-On','Operational','Total Classified','Utilization','VAT Ratio'],'Rule':['RPM=0, Speed=0','RPM>0, Speed=0','RPM>0, Speed>0','Missing-data interval >120 sec (or configured threshold), assumed not observed; all shorter state changes midpoint 50/50','Inconsistent sensor reading','Working','Stationary + Engine Off','Working + Stationary','Working + Stationary + Engine Off','Working + Stationary + Engine Off + Machine Off','Operational / (scheduled days × scheduled hours) ×100','Working / (Working+Stationary+Engine Off) ×100']})
    st.download_button('⬇ Download Machine-State Excel Report (.xlsx)',excel_bytes({'State Summary':state_summary,'Daily States Seconds':state_daily,'Detailed Telemetry':detailed,'Timestamp Intervals':whole_intervals,'Rules and Assumptions':rules_states}),file_name='Hydrema_Machine_State_Analysis.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',use_container_width=True)

st.divider()
st.caption('Vaarst MSc thesis research prototype · Cycle boundaries from audited register for matching source data, automatic candidates otherwise · GPS/telemetry uncertainty and UAV material-period compatibility must be reported.')
