"""Volvo ECR235EL prototype: timestamp-aware, rule-based state classification."""
from __future__ import annotations
from collections import defaultdict
from datetime import datetime, timedelta, date, time
from io import BytesIO
from pathlib import Path
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment

EXCEL_EPOCH = datetime(1899, 12, 30)
STATES = ('Working', 'Idle', 'Engine Off', 'Machine Off', 'Uncertain')


def engine_kpis(durations):
    """Calculated classification-based engine-on measures (not independently verified hours)."""
    working = float(durations.get('Working', 0))
    idle = float(durations.get('Idle', 0))
    engine_on = working + idle
    accounted = sum(float(durations.get(s, 0)) for s in STATES)
    return {
        'engine_on_seconds': engine_on,
        'working_pct_engine_on': 100 * working / engine_on if engine_on else None,
        'idle_pct_engine_on': 100 * idle / engine_on if engine_on else None,
        'engine_on_pct_span': 100 * engine_on / accounted if accounted else None,
    }



def productivity_kpis(durations, length_m):
    """Linear productivity for three distinct observed-time denominators."""
    if length_m is None:
        return None
    length=float(length_m)
    if not 0 <= length < float('inf'):
        raise ValueError('Excavated length must be nonnegative and finite')
    w=float(durations.get('Working',0)); i=float(durations.get('Idle',0)); o=float(durations.get('Engine Off',0)); missing=float(durations.get('Machine Off',0)); u=float(durations.get('Uncertain',0))
    denoms={'total_seconds': w+i+o+missing+u,'operational_seconds':w+i+o,'working_seconds':w}
    return {'length_m':length,**denoms,**{name: (3600*length/denoms[key] if denoms[key]>0 else None) for name,key in [
        ('overall_mph','total_seconds'),('operational_mph','operational_seconds'),('working_mph','working_seconds')]}}


def excel_time(value):
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime.combine(value, time.min)
    if isinstance(value, (int, float)):
        return EXCEL_EPOCH + timedelta(days=float(value))
    if isinstance(value, str):
        return datetime.fromisoformat(value.replace('Z', '+00:00')).replace(tzinfo=None)
    raise ValueError(f'Invalid timestamp {value!r}')


def numeric(x):
    if x is None or x == '':
        return None
    try:
        return float(x)
    except (TypeError, ValueError):
        return None


def classify(rpm, load):
    rpm, load = numeric(rpm), numeric(load)
    if rpm is None or load is None or rpm < 0 or load < 0:
        return 'Uncertain'
    if rpm == 0 and load == 0:
        return 'Engine Off'
    if 1 <= rpm <= 1200 and 1 <= load <= 15:
        return 'Idle'
    if rpm > 1200 and load >= 12:
        return 'Working'
    return 'Uncertain'


# Import is intentionally independent from the state/duration algorithm.
# User confirms suggested mappings before calculation.
import re
from zoneinfo import ZoneInfo

ALIASES = {
    'rpm': ('rpm', 'engine_rpm', 'engine_speed', 'engine_revolutions', 'engine_revolution', 'motor_rpm', 'rpm_value'),
    'engine_load': ('engine_load', 'engine_load_pct', 'engine_load_percent', 'engine_load_percentage',
                    'engine_load_percent_', 'engine_load_percentage_', 'load_pct', 'engine_load_value', 'motor_load'),
    'timestamp': ('timestamp', 'time_stamp', 'datetime', 'date_time', 'date_and_time', 'ts',
                  'recorded_at', 'recorded_time', 'reading_time', 'event_time', 'local_timestamp', 'time_denmark_full'),
    'date': ('date_denmark', 'date', 'local_date', 'reading_date', 'record_date', 'measurement_date'),
    'time': ('time_denmark', 'time', 'local_time', 'reading_clock', 'clock_time', 'measurement_time'),
    'vehicle': ('vehicle_id', 'machine_id', 'equipment_id', 'vehicle', 'machine', 'equipment', 'vehicle_name',
                'machine_name', 'equipment_name', 'vehicle_model', 'machine_model', 'sensor_id'),
}


def normalized_label(value):
    return re.sub(r'_+', '_', re.sub(r'[^a-z0-9]+', '_', str(value or '').strip().lower())).strip('_')


def guess_column(headers, kind):
    normalized = [normalized_label(h) for h in headers]
    for alias in ALIASES[kind]:
        if alias in normalized:
            return headers[normalized.index(alias)]
    return None


def workbook_preview(filename_or_bytes):
    """Return candidate worksheet metadata; scan a few top rows for headers."""
    source = BytesIO(filename_or_bytes) if isinstance(filename_or_bytes, bytes) else filename_or_bytes
    wb = load_workbook(source, read_only=True, data_only=True)
    results = []
    try:
        for sheet in wb:
            best = None
            for row_number, values in enumerate(sheet.iter_rows(min_row=1, max_row=min(sheet.max_row, 20), values_only=True), 1):
                headers = []
                seen = set()
                for i, value in enumerate(values):
                    if value is None or str(value).strip() == '':
                        continue
                    name = str(value).strip()
                    if name in seen:
                        name = f'{name} [column {i + 1}]'
                    headers.append((i, name))
                    seen.add(name)
                names = [name for _, name in headers]
                guesses = {kind: guess_column(names, kind) for kind in ALIASES}
                score = 2 * bool(guesses['rpm']) + 2 * bool(guesses['engine_load']) + 2 * bool(guesses['timestamp']) + bool(guesses['date']) + bool(guesses['time'])
                if best is None or score > best['score']:
                    best = {'header_row':row_number, 'columns':headers, 'guesses':guesses, 'score':score}
            if best is None:
                best = {'header_row':1,'columns':[],'guesses':{},'score':0}
            results.append({'sheet':sheet.title,'nrows':sheet.max_row, **best})
    finally:
        wb.close()
    return results


def parse_date_part(value):
    if isinstance(value, datetime): return value.date()
    if isinstance(value, date): return value
    if isinstance(value, (int,float)): return excel_time(value).date()
    txt = str(value).strip()
    for form in ('%Y-%m-%d','%d/%m/%Y','%d-%m-%Y','%Y/%m/%d','%m/%d/%Y'):
        try: return datetime.strptime(txt.split(' ')[0],form).date()
        except ValueError: pass
    return datetime.fromisoformat(txt).date()


def parse_time_part(value):
    if isinstance(value, datetime): return value.time()
    if isinstance(value, time): return value
    if isinstance(value, (int,float)): return excel_time(value).time()
    txt = str(value).strip()
    for form in ('%H:%M:%S.%f','%H:%M:%S','%H:%M'):
        try: return datetime.strptime(txt,form).time()
        except ValueError: pass
    return time.fromisoformat(txt)


def parse_full_timestamp(value, is_utc=False):
    if isinstance(value, datetime): dt = value
    elif isinstance(value, (int,float)): dt = excel_time(value)
    elif isinstance(value, str):
        txt = value.strip()
        try: dt = datetime.fromisoformat(txt.replace('Z','+00:00'))
        except ValueError:
            dt = None
            for form in ('%d/%m/%Y %H:%M:%S','%d-%m-%Y %H:%M:%S','%Y/%m/%d %H:%M:%S'):
                try: dt = datetime.strptime(txt,form); break
                except ValueError: pass
            if dt is None: raise ValueError(f'Cannot parse timestamp: {value!r}')
    else: raise ValueError(f'Cannot parse timestamp: {value!r}')
    if dt.tzinfo is not None:
        return dt.astimezone(ZoneInfo('Europe/Copenhagen')).replace(tzinfo=None)
    if is_utc:
        return dt.replace(tzinfo=ZoneInfo('UTC')).astimezone(ZoneInfo('Europe/Copenhagen')).replace(tzinfo=None)
    return dt


def load_mapped(filename_or_bytes, mapping):
    """Read a user-confirmed sheet and column mapping, no dependence on order or names.

    mapping fields: sheet, header_row, rpm, engine_load, timestamp OR (date,time),
    optional vehicle, vehicle_value, utc_naive. Column values are 0-based indexes.
    """
    source=BytesIO(filename_or_bytes) if isinstance(filename_or_bytes,bytes) else filename_or_bytes
    wb=load_workbook(source,read_only=True,data_only=True)
    try:
        sheet=wb[mapping['sheet']]
        rows=[]
        discarded=0
        for rownum, cells in enumerate(sheet.iter_rows(min_row=mapping['header_row']+1, values_only=True), start=mapping['header_row']+1):
            def field(key):
                ix=mapping.get(key)
                return cells[ix] if ix is not None and ix < len(cells) else None
            if mapping.get('vehicle') is not None and mapping.get('vehicle_value') is not None:
                if str(field('vehicle')).strip() != str(mapping['vehicle_value']).strip():
                    continue
            try:
                if mapping.get('timestamp') is not None:
                    ts_value=field('timestamp')
                    if ts_value in (None,''): continue
                    timestamp=parse_full_timestamp(ts_value,mapping.get('utc_naive',False))
                else:
                    if field('date') in (None,'') or field('time') in (None,''): continue
                    timestamp=datetime.combine(parse_date_part(field('date')),parse_time_part(field('time')))
            except (ValueError,TypeError,OverflowError):
                discarded+=1
                continue
            rpm=numeric(field('rpm')); load=numeric(field('engine_load'))
            rows.append({'timestamp':timestamp,'rpm':rpm,'engine_load':load,'state':classify(rpm,load),'source_row':rownum})
        rows.sort(key=lambda x:(x['timestamp'],x['source_row']))
        return rows,discarded
    finally:
        wb.close()


def load_volvo(filename_or_bytes):
    """Legacy convenience reader: auto-detect Volvo sheet on standardized exports."""
    specs=workbook_preview(filename_or_bytes)
    spec=next((x for x in specs if normalized_label(x['sheet'])=='volvo_ecr235el'),None)
    if spec is None: raise ValueError('No unambiguous Volvo worksheet; select worksheet and columns in the application.')
    g=spec['guesses']; pos={name:i for i,name in spec['columns']}
    if not g['rpm'] or not g['engine_load'] or not (g['timestamp'] or (g['date'] and g['time'])):
        raise ValueError('Map timestamp/date+time, RPM and engine load using the application.')
    mapping={'sheet':spec['sheet'],'header_row':spec['header_row'],'rpm':pos[g['rpm']],
             'engine_load':pos[g['engine_load']], 'timestamp':pos[g['timestamp']] if g['timestamp'] else None,
             'date':pos[g['date']] if g['date'] else None,'time':pos[g['time']] if g['time'] else None,
             'utc_naive': g['timestamp']=='ts'}
    return load_mapped(filename_or_bytes,mapping)[0]


def distribute(summary, start, end, state):
    """Split intervals at midnight, so monthly reports correctly credit each day."""
    t = start
    while t < end:
        midnight = datetime.combine(t.date() + timedelta(days=1), time.min)
        stop = min(end, midnight)
        summary[t.date()][state] += (stop-t).total_seconds()
        t = stop


def analyse(rows, max_regular_seconds=120):
    """Use actual same-day adjacent timestamps; midpoint for <= threshold.

    Long gaps > threshold are Machine Off (assumed) and never proof of a shutdown.
    Other inconsistent readings remain Uncertain. All durations in seconds.
    """
    if not rows:
        return [], {}
    result=[]
    daily=defaultdict(lambda:defaultdict(float))
    for i,r in enumerate(rows):
        out=dict(r)
        out.update({'next_timestamp':None, 'interval_seconds':0.0,
                    'counted_seconds':0.0,'allocation':'Final reading (no subsequent interval)',
                    'duration_by_state':{state:0. for state in STATES}})
        if i+1<len(rows):
            nxt=rows[i+1]
            if nxt['timestamp'].date()!=r['timestamp'].date():
                out['allocation']='Different dates; overnight gap excluded'
            else:
                seconds=(nxt['timestamp']-r['timestamp']).total_seconds()
                out['next_timestamp']=nxt['timestamp']
                out['interval_seconds']=max(0.,seconds)
                if seconds<=0:
                    out['allocation']='Nonpositive or repeated timestamp'
                elif seconds>max_regular_seconds:
                    out['allocation']='Gap exceeds 120 s threshold: Machine Off (Assumed)'
                    out['duration_by_state']['Machine Off']=seconds
                elif r['state']=='Uncertain' or nxt['state']=='Uncertain':
                    out['allocation']='Inconsistent telemetry: Uncertain interval'
                    out['duration_by_state']['Uncertain']=seconds
                elif r['state']==nxt['state']:
                    out['allocation']='Same recorded state: entire interval'
                    out['duration_by_state'][r['state']]=seconds
                else:
                    out['allocation']='Different recorded states: midpoint 50/50'
                    out['duration_by_state'][r['state']]=seconds/2
                    out['duration_by_state'][nxt['state']]=seconds/2
                for state, portion in out['duration_by_state'].items():
                    daily[r['timestamp'].date()][state]+=portion
                out['counted_seconds']=sum(out['duration_by_state'].values())
        result.append(out)
    for d in {r['timestamp'].date() for r in rows}:
        _=daily[d]
    return result,dict(sorted(daily.items()))


def hms(seconds):
    secs=round(seconds)
    h,rem=divmod(secs,3600)
    m,s=divmod(rem,60)
    return f'{h:02d}:{m:02d}:{s:02d}'


def make_report(rows, daily, max_regular_seconds=120, length_m=None):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    wb=Workbook(); summary=wb.active; summary.title='Summary'
    totals={state:sum(d.get(state,0) for d in daily.values()) for state in STATES}
    prod=productivity_kpis(totals,length_m) if length_m is not None else None
    summary.append(['Volvo ECR235EL | Machine-state analysis','Value'])
    for state in STATES: summary.append([state+' (h:m:s)',hms(totals[state])])
    working=totals['Working']; idle=totals['Idle']; off=totals['Engine Off']; missing=totals['Machine Off']
    for title,value in [('Engine-On',working+idle),('Operational',working+idle+off),('Total incl. Uncertain',sum(totals.values()))]:
        summary.append([title+' (h:m:s)',hms(value)])
    if prod:
        summary.append(['Excavation length (m)',length_m])
        for name,key in [('Actual productivity (m/h)','working_mph'),('Operational productivity (m/h)','operational_mph'),('Total productivity (m/h)','overall_mph')]:
            summary.append([name,prod[key]])
    summary.append(['Threshold for Machine Off (s)',max_regular_seconds])
    summary.append(['Method','Midpoint for changes ≤120s; longer gaps Machine Off; exclude overnight'])
    sheet=wb.create_sheet('Daily State Hours')
    sheet.append(['Date']+[k+' (seconds)' for k in STATES]+['Engine-On (seconds)','Operational (seconds)','Total (seconds)'])
    for d,values in daily.items():
        sheet.append([str(d)]+[values.get(k,0) for k in STATES]+[
            values.get('Working',0)+values.get('Idle',0),
            values.get('Working',0)+values.get('Idle',0)+values.get('Engine Off',0),
            sum(values.get(k,0) for k in STATES)])
    detail=wb.create_sheet('Reading and Allocation')
    detail.append(['Timestamp','RPM','Engine Load','Recorded State','Next Timestamp','Interval Seconds','Allocation Rule']+[k+' (seconds)' for k in STATES])
    for r in rows:
        amounts=r.get('duration_by_state',{})
        detail.append([str(r['timestamp']),r['rpm'],r['engine_load'],r['state'],str(r['next_timestamp']) if r['next_timestamp'] else '',r['interval_seconds'],r['allocation']]+[amounts.get(k,0) for k in STATES])
    rules=wb.create_sheet('Rules and Assumptions')
    for line in [
        ['Engine Off','RPM=0 and Engine Load=0'],
        ['Idle','RPM 1–1200; Load 1–15%'],
        ['Working','RPM>1200 and Load≥12%'],
        ['Uncertain','Inconsistent or missing reading'],
        ['Machine Off','Gaps exceeding 120s; unknown state, not measured engine shutdown'],
        ['Midpoint','Two different valid states and ≤120s: divide elapsed time equally'],
        ['Same state','≤120s: full interval allocated to same state'],
        ['Overnight','No interpolation across calendar-day boundaries'],
        ['Actual productivity','Excavation length / Working hours'],
        ['Operational productivity','Excavation length / (Working+Idle+Engine Off) hours'],
        ['Total productivity','Excavation length / all elapsed hours incl. Machine Off + Uncertain'],
        ['Alignment','Measured excavation length must correspond to selected telemetry dates'],
    ]:rules.append(line)
    for ws in wb:
        ws.freeze_panes='A2'
        ws.auto_filter.ref=ws.dimensions
        for cell in ws[1]:
            cell.font=Font(color='FFFFFF',bold=True)
            cell.fill=PatternFill('solid',fgColor='183B61')
        for i,col in enumerate(ws.columns,1):
            ws.column_dimensions[get_column_letter(i)].width=min(56,max(18,max(len(str(c.value or '')) for c in list(col)[:180])+2))
    b=BytesIO();wb.save(b);return b.getvalue()
