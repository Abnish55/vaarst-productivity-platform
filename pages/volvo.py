"""Volvo ECR235EL | simple thesis productivity dashboard.
Workflow: upload -> choose dates -> input trench length -> calculate -> explore.
The state and duration algorithms live in volvo_core.py (unchanged from v6).
"""
from datetime import date, datetime, timedelta
from io import BytesIO
import hashlib

import plotly.graph_objects as go
import streamlit as st
from openpyxl import load_workbook
from volvo_core import (STATES, workbook_preview, load_mapped, analyse,
                        make_report, hms, engine_kpis, productivity_kpis)

STUDY_START = date(2026, 9, 17)
STUDY_END = date(2026, 11, 5)
COLORS = {'Working':'#159F73','Idle':'#E7A83E','Engine Off':'#8898AB','Machine Off':'#8666CD','Uncertain':'#E26869'}

st.markdown('''<style>
.block-container{max-width:1180px;padding-top:1.75rem;padding-bottom:3rem}
[data-testid="stMetric"]{border:1px solid rgba(128,142,160,.22);border-radius:12px;padding:13px 15px;background:rgba(128,142,160,.055)}
[data-testid="stMetricLabel"]{font-size:.87rem}
[data-testid="stMetricValue"]{font-size:clamp(1.05rem,1.8vw,1.7rem)!important}
[data-testid="stMetricValue"] > div{white-space:nowrap!important;overflow:visible!important;text-overflow:clip!important}
</style>''', unsafe_allow_html=True)
st.caption('VAARST THESIS  /  VOLVO ECR235EL')
st.title('Excavator State & Productivity Dashboard')
st.write('Upload your Volvo telemetry, choose a date range and enter the excavated trench length. The system calculates the rest.')

@st.cache_data(show_spinner=False)
def inspect_workbook(contents):
    return workbook_preview(contents)

@st.cache_data(show_spinner=False)
def read_telemetry(contents, mapping):
    return load_mapped(contents, dict(mapping))


def auto_mapping(spec):
    positions={label:idx for idx,label in spec['columns']}
    guesses=spec['guesses']
    mapping={'sheet':spec['sheet'],'header_row':spec['header_row'],
             'rpm':positions.get(guesses.get('rpm')),
             'engine_load':positions.get(guesses.get('engine_load')),
             'timestamp':positions.get(guesses.get('timestamp')),
             'date':positions.get(guesses.get('date')),
             'time':positions.get(guesses.get('time')),
             'vehicle':None,'vehicle_value':None,
             'utc_naive':guesses.get('timestamp') in ('ts','timestamp_utc','utc_timestamp')}
    return mapping


def valid_mapping(m):
    fields=[m['rpm'],m['engine_load']]
    if m['timestamp'] is not None:
        fields.append(m['timestamp'])
    else:
        fields += [m['date'],m['time']]
    return all(v is not None for v in fields) and len(set(fields))==len(fields)


def label_choice(label, options, suggested, key):
    available=[None] + [idx for idx,_ in options]
    names={None:'— Select a column —',**{idx:name for idx,name in options}}
    return st.selectbox(label, available, index=available.index(suggested) if suggested in available else 0,
                        format_func=lambda x:names[x], key=key)

# Persist ordinary input values separately from widget state because Streamlit
# removes widget keys for pages that are not active.
def persist_volvo_input(widget_key):
    st.session_state['persistent_'+widget_key] = st.session_state[widget_key]
def restore_volvo_input(widget_key):
    saved_key='persistent_'+widget_key
    if widget_key not in st.session_state and saved_key in st.session_state:
        st.session_state[widget_key] = st.session_state[saved_key]

st.markdown('### 1. Upload Excel file')
file=st.file_uploader('Choose Volvo telemetry workbook',type=['xlsx'],label_visibility='collapsed',key='volvo_upload_widget')
if file is not None:
    st.session_state['volvo_saved_bytes']=file.getvalue()
    st.session_state['volvo_saved_filename']=file.name
if file is None and not st.session_state.get('volvo_saved_bytes'):

    st.info('Start by uploading an Excel workbook containing timestamps, RPM and engine-load values.')
    st.stop()
raw=st.session_state['volvo_saved_bytes']
if file is None: st.success('Reusing the Volvo Excel file uploaded earlier in this browser session.')
try:
    specs=inspect_workbook(raw)
except Exception as exc:
    st.error(f'Cannot open Excel file: {exc}')
    st.stop()
if not specs:
    st.error('The workbook contains no readable worksheets.')
    st.stop()

preferred=max(range(len(specs)),key=lambda i:(int('volvo' in specs[i]['sheet'].lower()), specs[i]['score']))
selected=specs[preferred]
base_map=auto_mapping(selected)
needs_setup=(not valid_mapping(base_map) or 'volvo' not in selected['sheet'].lower())
if not needs_setup:
    st.success(f"Detected **{selected['sheet']}** — {max(0,selected['nrows']-selected['header_row']):,} source rows. Timestamp, RPM and engine-load columns recognized.")
else:
    st.warning('Please confirm the worksheet and columns once. The file format could not be identified unambiguously.')

with st.expander('Advanced Excel settings — only if the automatic import needs correction',expanded=needs_setup):
    selected_idx=st.selectbox('Excel worksheet',list(range(len(specs))),index=preferred,
                             format_func=lambda i:f"{specs[i]['sheet']} ({max(0,specs[i]['nrows']-specs[i]['header_row']):,} rows)")
    selected=specs[selected_idx]
    base_map=auto_mapping(selected)
    opts=selected['columns']
    st.caption('The app guesses the required fields. You only need to adjust these if its suggestions are wrong.')
    left,right=st.columns(2)
    with left: rpm=label_choice('RPM',opts,base_map['rpm'],'rpm_field')
    with right: load=label_choice('Engine load',opts,base_map['engine_load'],'load_field')
    timestamp_mode=st.radio('Time format',['One timestamp column','Separate date and time columns'],
                            index=0 if base_map['timestamp'] is not None else 1,horizontal=True)
    ts=dt=tm=None
    if timestamp_mode.startswith('One'):
        ts=label_choice('Timestamp',opts,base_map['timestamp'],'ts_field')
    else:
        dcol,tcol=st.columns(2)
        with dcol:dt=label_choice('Date',opts,base_map['date'],'date_field')
        with tcol:tm=label_choice('Time',opts,base_map['time'],'time_field')
    utc_naive=st.checkbox('Timestamp values are in UTC (not Denmark local time)',
                          value=base_map['utc_naive'],help='Only select when the single timestamp column is UTC without an offset.') if ts is not None else False
    st.caption('If multiple machines are combined in one worksheet, filter to Volvo before analysis.')
    candidates=[None] + [idx for idx,_ in opts]
    vehicle_idx=st.selectbox('Machine identifier column (optional)',candidates,
                             index=candidates.index(base_map['vehicle']) if base_map['vehicle'] in candidates else 0,
                             format_func=lambda idx:'— Volvo-only worksheet —' if idx is None else dict(opts)[idx])
    vehicle_value=None
    if vehicle_idx is not None:
        wb=load_workbook(BytesIO(raw),read_only=True,data_only=True)
        try:
            vals=set()
            for rr in wb[selected['sheet']].iter_rows(min_row=selected['header_row']+1, values_only=True):
                if vehicle_idx < len(rr) and rr[vehicle_idx] is not None:
                    vals.add(str(rr[vehicle_idx]).strip())
                if len(vals)>200:break
        finally: wb.close()
        values=sorted(vals)
        vehicle_value=st.selectbox('Select Volvo machine identifier',values,index=None,
                                   placeholder='Choose Volvo',help='Prevents combining different machines.')
    mapping={'sheet':selected['sheet'],'header_row':selected['header_row'],
             'rpm':rpm,'engine_load':load,'timestamp':ts,'date':dt,'time':tm,
             'vehicle':vehicle_idx,'vehicle_value':vehicle_value,'utc_naive':utc_naive}

if not valid_mapping(mapping):
    st.error('Select RPM, engine load and the timestamp (or date + time) columns under Advanced Excel settings.')
    st.stop()
if vehicle_idx is not None and vehicle_value is None:
    st.error('Select the Volvo identifier in Advanced Excel settings to avoid mixing machines.')
    st.stop()
if 'volvo' not in selected['sheet'].lower() and vehicle_idx is None:
    st.warning('The worksheet is not named Volvo. Please make sure it contains **only Volvo readings**, or select its machine identifier under Advanced settings.')

try:
    with st.spinner('Reading telemetry...'):
        rows,invalid=read_telemetry(raw,tuple(sorted(mapping.items())))
except Exception as exc:
    st.error(f'Could not read the selected data: {exc}')
    st.stop()
if not rows:
    st.error('No valid telemetry rows found. Check the column selections in Advanced Excel settings.')
    st.stop()
if invalid:
    st.warning(f'{invalid} rows had unreadable timestamps and were skipped.')
st.caption(f'Loaded {len(rows):,} Volvo readings · Available dates: {rows[0]["timestamp"]:%d %b %Y} to {rows[-1]["timestamp"]:%d %b %Y}')

restore_volvo_input('volvo_period_mode')
st.markdown('### 2. Choose analysis dates')
mode=st.radio('Analysis period',['Whole research period','Specific date range'],horizontal=True,
              label_visibility='collapsed',key='volvo_period_mode',on_change=persist_volvo_input,args=('volvo_period_mode',))
if mode=='Whole research period':
    start,end=STUDY_START,STUDY_END
    st.caption('17 September 2026 – 5 November 2026')
else:
    c1,c2=st.columns(2)
    with c1:
        restore_volvo_input('volvo_start_date')
        start=st.date_input('Start date',max(STUDY_START,min(rows[0]['timestamp'].date(),STUDY_END)),min_value=STUDY_START,max_value=STUDY_END,key='volvo_start_date',on_change=persist_volvo_input,args=('volvo_start_date',))
    with c2:
        restore_volvo_input('volvo_end_date')
        end=st.date_input('End date',min(STUDY_END,max(rows[-1]['timestamp'].date(),STUDY_START)),min_value=STUDY_START,max_value=STUDY_END,key='volvo_end_date',on_change=persist_volvo_input,args=('volvo_end_date',))
    if start>end:
        st.error('End date must be on or after start date.')
        st.stop()
st.caption('Both the **starting and ending dates are included**. Every day is calculated separately from its first to last reading, so overnight gaps are excluded.')

restore_volvo_input('volvo_length_input')
st.markdown('### 3. Enter excavated trench length')
length_input=st.text_input('Length completed during selected period (metres)',key='volvo_length_input',on_change=persist_volvo_input,args=('volvo_length_input',),placeholder='e.g. 250.5',
                           help='Enter the UAV/survey-measured trench length for exactly the selected dates. The app does not infer length from GPS machine travel.')
st.caption('The length is supplied by the user; it is not calculated from the uploaded Excel file.')

pressed=st.button('Calculate state durations & productivity',type='primary',use_container_width=True)
signature=hashlib.sha256(raw).hexdigest()+str(sorted(mapping.items()))+str(start)+str(end)+length_input
if pressed:
    try:
        length=float(length_input.replace(',','.'))
    except (ValueError,TypeError):
        st.error('Please enter a valid excavated length in metres before calculating.')
        st.stop()
    if not (0 <= length < float('inf')):
        st.error('Excavated length must be a nonnegative finite number.')
        st.stop()
    st.session_state['volvo_last_calculation']=signature
if st.session_state.get('volvo_last_calculation')!=signature:
    st.stop()
length=float(length_input.replace(',','.'))
filtered=[r for r in rows if start <= r['timestamp'].date() <= end]
if not filtered:
    st.error('No Volvo readings exist within this date range. Select another period or upload a more complete file.')
    st.stop()
if start<rows[0]['timestamp'].date() or end>rows[-1]['timestamp'].date():
    st.warning('The selected dates extend beyond the uploaded file. The results are **partial**; upload the complete dataset before using these figures in your thesis.')
classified,daily=analyse(filtered,max_regular_seconds=120)
totals={s:sum(day.get(s,0) for day in daily.values()) for s in STATES}
kpis=engine_kpis(totals)
prod=productivity_kpis(totals,length)

st.divider()
st.header('Analysis results')
st.caption(f'{start:%d %b %Y} – {end:%d %b %Y} · {len(filtered):,} readings · {len(daily)} dates with readings · Measured length {length:g} m')
st.info('**All Volvo readings** in the selected period are included. Short state changes use the midpoint method; timestamp gaps >120 seconds are **Machine Off (Assumed)**, which does not prove a physical engine shutdown.')
def pretty_seconds(seconds):
    seconds=round(float(seconds))
    h,rem=divmod(seconds,3600);m,s=divmod(rem,60)
    return f'{h}h {m:02d}m {s:02d}s' if h else f'{m}m {s:02d}s'
st.subheader('Machine-state durations')
for j in range(0,len(STATES),2):
    columns=st.columns(2)
    for col,state in zip(columns,STATES[j:j+2]):
        col.metric(state,pretty_seconds(totals[state]))
working=totals['Working'];idle=totals['Idle'];off=totals['Engine Off'];unknown=totals['Machine Off'];uncertain=totals['Uncertain']
engine_on=working+idle;operational=engine_on+off;total_time=sum(totals.values())
st.subheader('Time summary')
summary_cols=st.columns(3)
summary_cols[0].metric('Engine-On Time',pretty_seconds(engine_on))
summary_cols[1].metric('Operational Time',pretty_seconds(operational))
summary_cols[2].metric('Total Elapsed Time',pretty_seconds(total_time))
st.subheader('Three linear productivity measures')
pcols=st.columns(3)
for col,name,key,denominator,formula in zip(pcols,
        ['Actual Productivity','Operational Productivity','Total Productivity'],
        ['working_mph','operational_mph','overall_mph'],
        ['working_seconds','operational_seconds','total_seconds'],
        ['Length ÷ Working','Length ÷ (Working + Idle + Engine Off)','Length ÷ all elapsed state time']):
    value=prod[key]
    col.metric(name,f'{value:.2f} m/h' if value is not None else 'N/A')
    col.caption(f'{formula} · {pretty_seconds(prod[denominator])}')
st.caption('Time is calculated from exact timestamps using midpoint changes ≤120 s. Total productivity includes Machine Off and Uncertain intervals. Length must correspond to the chosen period.')
st.subheader('Graphs, classified readings & Excel report')
tab1,tab2,tab3=st.tabs(['Daily bar graph','Classified Excel readings','Download report'])
with tab1:
    fig=go.Figure()
    for state in STATES:
        fig.add_bar(name=state,x=[d.isoformat() for d in daily],
                    y=[daily[d].get(state,0)/3600 for d in daily],marker_color=COLORS[state],
                    hovertemplate='%{x}<br>'+state+': %{y:.2f} hours<extra></extra>')
    fig.update_layout(barmode='stack',xaxis_title='Date',yaxis_title='Hours',height=420,
                      margin=dict(l=12,r=8,t=18,b=12),legend_title_text='Machine state / accounting')
    st.plotly_chart(fig,use_container_width=True)
    st.caption('Each bar represents the interval from the first to the last reading on that date. No overnight durations are counted.')
with tab2:
    view=[{'Timestamp':r['timestamp'],'RPM':r['rpm'],'Engine load':r['engine_load'],
           'State':r['state'],'Next reading':r['next_timestamp'],'Interval (s)':r['interval_seconds'],
           'Allocation Rule':r['allocation'],**{s+' (seconds)':r['duration_by_state'].get(s,0) for s in STATES}} for r in classified]
    st.dataframe(view,use_container_width=True,hide_index=True,height=360)
with tab3:
    try:
        report=make_report(classified,daily,max_regular_seconds=120,length_m=length)
        st.download_button('Download full Excel analysis',report,
            file_name=f'Volvo_Productivity_{start}_to_{end}.xlsx',
            mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',type='primary')
        st.caption('Includes state totals, productivity metrics, daily summaries and classified source readings.')
    except Exception as exc:
        st.error(f'Excel report could not be generated: {exc}')

with st.expander('Research methodology & classification rules'):
    st.markdown("""| State | RPM | Engine load |
|---|---|---|
| Engine Off | 0 | 0 |
| Idle | 1–1200 | 1–15% |
| Working | >1200 | ≥12% |
| Machine Off (Assumed) | Gap >120 seconds | Unknown |
| Uncertain | Other / inconsistent | — |

**Time interpolation:** Exact adjacent timestamps within each calendar date. Same state for gaps ≤120 seconds: full interval. Different valid states for gaps ≤120 seconds: midpoint 50/50. Longer gaps: Machine Off (Assumed). Overnight intervals: excluded. Inconsistent readings: Uncertain.

**Actual productivity:** excavated length / Working hours. **Operational productivity:** length / (Working + Idle + Engine Off) hours. **Total productivity:** length / all elapsed time, including Machine Off and Uncertain. All are m/hour and depend on aligned survey distance and telemetry dates.""")
