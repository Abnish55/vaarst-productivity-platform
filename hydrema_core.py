"""Hydrema analytics core: testable independently of Streamlit.

Intervals are always computed within a local calendar day. Observed states are
sample states; interval categories represent documented allocation assumptions.
"""
from __future__ import annotations

from datetime import datetime
from io import BytesIO
from pathlib import Path
import re
import zipfile
import xml.etree.ElementTree as ET

import numpy as np
import pandas as pd
from shapely.geometry import Point, Polygon

STATES = ('Engine Off', 'Stationary', 'Working', 'Uncertain')
TIME_CATEGORIES = ('Working', 'Stationary', 'Engine Off', 'Machine Off', 'Uncertain')


def _time_strings(values):
    def fmt(x):
        if pd.isna(x): return None
        if hasattr(x, 'strftime'): return x.strftime('%H:%M:%S')
        if isinstance(x, (int, float, np.integer, np.floating)):
            if 0 <= float(x) < 1:
                seconds = round(float(x) * 86400)
                return f'{(seconds // 3600) % 24:02d}:{(seconds // 60) % 60:02d}:{seconds % 60:02d}'
        s = str(x).strip()
        if re.fullmatch(r'\d{1,2}:\d{2}(:\d{2}(\.\d+)?)?', s): return s
        try: return pd.to_datetime(s).strftime('%H:%M:%S')
        except Exception: return s
    return values.map(fmt)


def read_telemetry(file, sheet=None):
    """Accept raw site-wide workbook, single-sheet workbook or CSV."""
    file_name = getattr(file, 'name', str(file))
    if hasattr(file, 'seek'): file.seek(0)
    if str(file_name).lower().endswith('.csv'):
        raw = pd.read_csv(file, encoding='utf-8-sig', low_memory=False)
    else:
        xls = pd.ExcelFile(file)
        candidates = [s for s in xls.sheet_names if 'hydrema' in s.lower()]
        sheet = sheet if sheet is not None else (candidates[0] if candidates else xls.sheet_names[0])
        raw = pd.read_excel(xls, sheet_name=sheet)
    raw.columns = [str(c).strip().lower().replace(' ', '_') for c in raw.columns]
    # Audit workbooks label coordinates Latitude/Longitude; raw IoT exports use lat/lon.
    # Without these aliases every audit row has 'No GPS' and cycle count becomes zero.
    for original, normalized in [('latitude','lat'), ('longitude','lon')]:
        if normalized not in raw.columns and original in raw.columns:
            raw=raw.rename(columns={original:normalized})
    if 'rpm' not in raw or ('speed' not in raw and 'speed_kph' not in raw):
        raise ValueError('Telemetry must contain rpm and speed (or speed_kph) columns.')
    if 'date_denmark' in raw and 'time_denmark' in raw:
        dates = pd.to_datetime(raw['date_denmark'], errors='coerce').dt.strftime('%Y-%m-%d')
        times = _time_strings(raw['time_denmark'])
        timestamp = pd.to_datetime(dates + ' ' + times, errors='coerce')
    elif 'ts_denmark' in raw:
        timestamp = pd.to_datetime(raw['ts_denmark'].astype(str).str.slice(0,19), errors='coerce')
    elif 'timestamp' in raw:
        timestamp = pd.to_datetime(raw['timestamp'].astype(str).str.slice(0,19), errors='coerce')
    elif 'date' in raw and 'time' in raw:
        dates = pd.to_datetime(raw['date'], errors='coerce').dt.strftime('%Y-%m-%d')
        timestamp = pd.to_datetime(dates + ' ' + _time_strings(raw['time']), errors='coerce')
    else:
        raise ValueError('Provide ts_denmark, timestamp, or date_denmark + time_denmark columns.')
    df = raw.copy()
    df['timestamp'] = timestamp
    # The source contains both speed and speed_kph. Consistently prefer the agreed 'speed'.
    chosen_speed = 'speed' if 'speed' in df else 'speed_kph'
    for key in ('rpm',chosen_speed,'lat','lon','engine_load','sat_count'):
        if key in df: df[key] = pd.to_numeric(df[key], errors='coerce')
    df['speed_used'] = df[chosen_speed]
    df = df.dropna(subset=['timestamp']).sort_values('timestamp',kind='stable').drop_duplicates(subset=['timestamp'], keep='first').reset_index(drop=True)
    df['date'] = df.timestamp.dt.strftime('%Y-%m-%d')
    df['time'] = df.timestamp.dt.strftime('%H:%M:%S')
    df['state'] = np.select([
        (df.rpm == 0) & (df.speed_used == 0),
        (df.rpm > 0) & (df.speed_used == 0),
        (df.rpm > 0) & (df.speed_used > 0),
    ], ['Engine Off','Stationary','Working'], default='Uncertain')
    return df


def classify_intervals(df, gap_s=120.0):
    """Exact adjacent timestamps, split within a day only.

    Long gaps > gap_s: Machine Off (assumed). All short changes between
    Engine Off, Stationary and Working use a midpoint 50/50 allocation.
    Inconsistent samples: Uncertain.
    """
    records=[]
    col = df.reset_index(drop=True)
    for date, part in col.groupby('date',sort=True):
        a=part.reset_index(drop=True)
        for i in range(len(a)-1):
            v=a.iloc[i]; w=a.iloc[i+1]
            seconds=(w.timestamp-v.timestamp).total_seconds()
            if seconds <=0: continue
            shares={c:0. for c in TIME_CATEGORIES}
            if seconds > gap_s: label='Machine Off — data gap';shares['Machine Off']=seconds
            elif v.state=='Uncertain' or w.state=='Uncertain':label='Uncertain transition'; shares['Uncertain']=seconds
            elif v.state==w.state:
                label=v.state
                shares[v.state]=seconds
            else:
                label=f'{v.state} ↔ {w.state} (midpoint 50/50)'
                shares[v.state]=seconds/2
                shares[w.state]=seconds/2
            records.append(dict(date=date,start=v.timestamp,end=w.timestamp,duration_seconds=seconds,
                start_rpm=v.rpm, start_speed=v.speed_used,end_rpm=w.rpm,end_speed=w.speed_used,
                start_state=v.state,end_state=w.state,category=label,**shares))
    return pd.DataFrame(records)


def summarize_intervals(intervals, days=None):
    fields=list(TIME_CATEGORIES)
    if intervals.empty:
        out=pd.DataFrame(columns=['date']+fields+['Total','VAT','NVAT','Engine running','Classified machine time'])
    else:
        out=intervals.groupby('date',as_index=False)[fields].sum()
    if days is not None:
        out=out.set_index('date').reindex(list(days),fill_value=0).rename_axis('date').reset_index()
    for field in fields:
        if field not in out: out[field]=0.
    out['Total']=out[fields].sum(axis=1)
    out['VAT']=out['Working']
    out['NVAT']=out['Stationary']+out['Engine Off']
    out['Engine running']=out['Working']+out['Stationary']
    out['Classified machine time']=out['VAT']+out['NVAT']
    return out


def _source_bytes(upload):
    if isinstance(upload,(str,Path)):return Path(upload).read_bytes()
    if isinstance(upload,bytes):return upload
    upload.seek(0);return upload.read()


def parse_zones(upload):
    """Read simple KML or KMZ polygons; ignore coordinate-point Placemarks."""
    content=_source_bytes(upload)
    if content[:2]==b'PK':
        with zipfile.ZipFile(BytesIO(content)) as z:
            names=[n for n in z.namelist() if n.lower().endswith('.kml')]
            if not names:raise ValueError('The KMZ contains no KML file.')
            content=z.read(names[0])
    root=ET.fromstring(content)
    ns={'k':'http://www.opengis.net/kml/2.2'}
    zones={}
    for pm in root.findall('.//k:Placemark',ns):
        name=(pm.findtext('k:name',default='',namespaces=ns) or '').lower()
        if not pm.findall('.//k:Polygon',ns):continue
        if 'excavat' in name or 'load' in name:category='Excavation'
        elif 'dump' in name:category='Dumping'
        elif 'haul' in name or 'travel' in name or 'road' in name:category='Hauling'
        elif 'park' in name:category='Parking'
        else:continue
        coords=pm.findtext('.//k:outerBoundaryIs/k:LinearRing/k:coordinates',namespaces=ns)
        if not coords:continue
        coords2=[]
        for triple in coords.strip().split():
            parts=triple.split(',')
            if len(parts)>=2:coords2.append((float(parts[0]),float(parts[1])))
        if len(coords2)<4:continue
        shape=Polygon(coords2)
        if not shape.is_valid:shape=shape.buffer(0)
        if not shape.is_empty:
            zones[category]=shape if category not in zones else zones[category].union(shape)
    if not {'Excavation','Dumping'} <= set(zones):
        raise ValueError('KML/KMZ must contain polygons named Excavation (or Loading) and Dumping.')
    return zones


def assign_zones(df,zones,buffer_m=0.0):
    """Zone membership from polygon coordinates (lon,lat); optional conservative GPS buffer.
    Buffer approximation is local scale at Vaarst; keep 0 by default for exact reference.
    """
    buffered={}
    for name,p in zones.items():
        if buffer_m:
            # Local lon/lat scaling handled by a latitude-aware affine transform.
            from shapely.affinity import scale
            latitude=56.936
            xm=111320*np.cos(np.deg2rad(latitude));ym=111320
            metric=scale(p,xfact=xm,yfact=ym,origin=(0,0))
            buffered[name]=scale(metric.buffer(buffer_m),xfact=1/xm,yfact=1/ym,origin=(0,0))
        else:buffered[name]=p
    order=['Excavation','Dumping','Parking','Hauling']
    result=df.copy()
    def detect(row):
        if pd.isna(row.get('lon')) or pd.isna(row.get('lat')):return 'No GPS'
        pt=Point(float(row['lon']),float(row['lat']))
        for zone in order:
            if zone in buffered and buffered[zone].covers(pt):return zone
        return 'Outside'
    result['zone']=result.apply(detect,axis=1)
    return result


def load_verified_cycles(csv_file):
    if hasattr(csv_file,'seek'):csv_file.seek(0)
    c=pd.read_csv(csv_file,encoding='utf-8-sig')
    rename={'start':'Start','end':'End','date':'Date','dumping':'Dumping','first_movement':'First movement','end_zone':'End zone','cycle_duration_s':'Duration (s)','stop_confirmation':'Stop confirmation','route':'Route'}
    c=c.rename(columns=rename)
    if not {'Date','Start','End'}.issubset(c.columns):raise ValueError('Cycle register needs Date, Start and End.')
    c['Date']=pd.to_datetime(c['Date']).dt.strftime('%Y-%m-%d')
    c['start_dt']=pd.to_datetime(c['Date']+' '+c['Start'].astype(str))
    c['end_dt']=pd.to_datetime(c['Date']+' '+c['End'].astype(str))
    c=c[c.end_dt>c.start_dt].copy().sort_values('start_dt').reset_index(drop=True)
    c['Cycle']= ['H%03d'%(n+1) for n in range(len(c))]
    if 'Duration (s)' not in c:c['Duration (s)']=(c.end_dt-c.start_dt).dt.total_seconds()
    c['Duration (min)']=c['Duration (s)']/60
    return c


def load_embedded_audited_cycles(excel_blob, filename):
    """Use the cycle register only if the uploaded .xlsx itself contains an audit sheet.

    This is distinct from automatic GPS detection; caller must label provenance.
    """
    if excel_blob is None or not str(filename).lower().endswith('.xlsx'):
        return None
    xls=pd.ExcelFile(BytesIO(excel_blob))
    if 'Cycle Register' not in xls.sheet_names:
        return None
    raw=pd.read_excel(xls, sheet_name='Cycle Register')
    required={'Date','Start','End'}
    if not required.issubset(raw.columns):
        return None
    raw=raw.rename(columns={'Cycle ID':'Cycle','First Dumping':'Dumping',
        'Stop confirmed at':'Stop confirmation','Observed route':'Route'})
    raw['Date']=pd.to_datetime(raw['Date'],errors='coerce').dt.strftime('%Y-%m-%d')
    raw['start_dt']=pd.to_datetime(raw['Date']+' '+raw['Start'].astype(str),errors='coerce')
    raw['end_dt']=pd.to_datetime(raw['Date']+' '+raw['End'].astype(str),errors='coerce')
    raw=raw.dropna(subset=['start_dt','end_dt'])
    raw=raw[raw.end_dt>raw.start_dt].sort_values('start_dt').reset_index(drop=True)
    if 'Duration (s)' not in raw.columns:
        raw['Duration (s)']=(raw.end_dt-raw.start_dt).dt.total_seconds()
    raw['Duration (min)']=pd.to_numeric(raw['Duration (s)'],errors='coerce')/60
    return raw


def join_verified_cycles(df,verified):
    """Only cycles whose start/end timestamp can be matched against the uploaded records.
    This prevents displaying 188 benchmark cycles for unrelated uploaded data.
    """
    timestamps=set(df.timestamp)
    matched=verified[verified.start_dt.isin(timestamps)&verified.end_dt.isin(timestamps)].copy()
    return matched


def haversine_m(a,b):
    from math import radians,cos,sin,asin,sqrt
    lat1,lon1=a;lat2,lon2=b
    dlat=radians(lat2-lat1);dlon=radians(lon2-lon1)
    return 6371000*2*asin(sqrt(sin(dlat/2)**2+cos(radians(lat1))*cos(radians(lat2))*sin(dlon/2)**2))


def detect_candidate_cycles(df, max_departure_gap_s=120, stop_distance_m=10):
    """Independent *candidate* detector. Do not equate its results to audited 188 unless validated.

    Start: a stopped Excavation point followed by positive RPM+speed leaving loading.
    Dumping: an observed GPS visit. End: stationary return at Excavation or Parking,
    confirmed by next compatible stationary GPS point. No max cycle time.
    """
    if 'zone' not in df:raise ValueError('GPS zones must be assigned first.')
    found=[]
    for day, group in df.groupby('date',sort=True):
        a=group.reset_index(drop=True)
        phase='seek';start=None;first_move=None;dump=None;end=None
        for i in range(1,len(a)):
            r=a.iloc[i];prev=a.iloc[i-1]
            if phase=='seek':
                if prev.zone=='Excavation' and prev.speed_used==0 and r.state=='Working' and (r.timestamp-prev.timestamp).total_seconds()<=max_departure_gap_s:
                    start=prev;first_move=r;dump=None;phase='outbound'
            elif phase=='outbound':
                if r.zone=='Dumping':dump=r;phase='return'
                elif r.zone=='Excavation' and r.speed_used==0 and r.state=='Engine Off' and prev.zone=='Excavation':
                    # No Dumping visit yet, reset to most recent loading stop.
                    start=r
            elif phase=='return':
                if r.zone in ('Excavation','Parking') and r.speed_used==0 and r.state in ('Engine Off','Stationary'):
                    end=r;phase='confirm'
            elif phase=='confirm':
                if r.zone==end.zone and r.speed_used==0 and r.state in ('Engine Off','Stationary') and not pd.isna(r.lat) and not pd.isna(end.lat):
                    distance=haversine_m((end.lat,end.lon),(r.lat,r.lon))
                    if distance<=stop_distance_m:
                        elapsed=(end.timestamp-start.timestamp).total_seconds()
                        if elapsed>0:
                            found.append({'Date':day,'Start':start.time,'End':end.time,'First movement':first_move.time,
                               'Dumping':dump.time,'End zone':end.zone,'Stop confirmation':r.time,
                               'Duration (s)':elapsed,'Duration (min)':elapsed/60,'Stop displacement (m)':distance,
                               'start_dt':start.timestamp,'end_dt':end.timestamp})
                        phase='seek';start=None;dump=None;end=None
                    elif r.state=='Working' or r.zone not in ('Excavation','Parking'):
                        phase='return'
                elif r.state=='Working' and r.zone not in ('Excavation','Parking'):
                    phase='return'
                elif r.zone!=end.zone and r.zone in ('Excavation','Parking') and r.speed_used==0:
                    end=r
    cycles=pd.DataFrame(found)
    if not cycles.empty: cycles['Cycle']=['A%03d'%(i+1) for i in range(len(cycles))]
    return cycles


def by_cycle_intervals(df,cycles,gap_s=120):
    """Compute interval totals afresh for each cycle, avoiding time outside cycles."""
    totals=[]; interval_frames=[]
    for _,c in cycles.iterrows():
        sub=df[(df.timestamp>=c.start_dt)&(df.timestamp<=c.end_dt)].copy()
        iv=classify_intervals(sub,gap_s=gap_s)
        d={k:float(iv[k].sum()) if not iv.empty else 0 for k in TIME_CATEGORIES}
        d.update({'Cycle':c.Cycle,'Date':c.Date,'Start':c.Start,'End':c.End,'Duration (s)':(c.end_dt-c.start_dt).total_seconds()})
        d['VAT']=d['Working'];d['NVAT']=d['Engine Off']+d['Stationary'];d['Engine running']=d['Working']+d['Stationary']
        d['Unallocated (s)']=d['Duration (s)']-sum(d[k] for k in TIME_CATEGORIES)
        totals.append(d)
        if not iv.empty:
            iv['Cycle']=c.Cycle;interval_frames.append(iv)
    return pd.DataFrame(totals),pd.concat(interval_frames,ignore_index=True) if interval_frames else pd.DataFrame()


def fmt_seconds(sec):
    sec=int(round(float(sec)))
    return f'{sec//3600:02d}:{(sec%3600)//60:02d}:{sec%60:02d}'
