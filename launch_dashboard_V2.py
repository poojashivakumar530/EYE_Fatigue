import os, json, csv, re, time, threading, http.server, webbrowser, hashlib, io, urllib.parse
from pathlib import Path
from datetime import datetime

def ensure(pkg, import_as=None):
    try:
        __import__(import_as or pkg)
    except ImportError:
        import subprocess, sys
        subprocess.check_call([sys.executable, "-m", "pip", "install", pkg, "-q",
                               "--break-system-packages"], stdout=subprocess.DEVNULL)

ensure("openpyxl")
ensure("reportlab")
ensure("matplotlib")

import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.lib.styles import ParagraphStyle
from reportlab.platypus import (SimpleDocTemplate, Paragraph, Spacer, Table,
                                 TableStyle, Image as RLImage, HRFlowable,
                                 KeepTogether)
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT, TA_JUSTIFY

BASE_DIR  = Path(__file__).parent / "fatigue_detection_data"
PORT      = 8765
POLL_SECS = 4

_lock      = threading.Lock()
_sessions  = []
_last_hash = ""

def detect_shift_from_hour(dt_str):
    m = re.search(r'[T\s_](\d{2}):', str(dt_str or ''))
    h = int(m.group(1)) if m else 0
    if  5 <= h < 12: return "Morning Shift"
    if 12 <= h < 17: return "Afternoon Shift"
    if 17 <= h < 21: return "Evening Shift"
    return "Night Shift"

def sf(v, d=0.0):
    try:    return float(v)
    except: return d

def si(v, d=0):
    try:    return int(float(v))
    except: return d

def avg(lst): return round(sum(lst)/len(lst), 4) if lst else 0

def read_xlsx(folder):
    xlsx_path = folder / "fatigue_data.xlsx"
    if not xlsx_path.exists():
        return None
    try:
        wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        wb.close()
    except Exception as e:
        print(f"  [WARN] {xlsx_path.name}: {e}")
        return None
    if len(rows) < 2:
        return None

    headers = [str(h).strip() if h else '' for h in rows[0]]
    def col(name):
        try:    return headers.index(name)
        except: return None

    i_time=col('Timestamp'); i_date=col('Date'); i_driver=col('Driver Name')
    i_badge=col('Badge ID'); i_shift=col('Shift'); i_dfri=col('DFRI Score')
    i_ear=col('EAR'); i_perclos=col('PERCLOS (%)'); i_mar=col('MAR')
    i_blinks=col('Total Blinks'); i_yawns=col('Total Yawns')
    i_micro=col('Total Micro-Sleeps'); i_brate=col('Blink Rate (30s)')
    i_alert=col('Alert Level'); i_break=col('Break Urgency')
    i_fstate=col('Fatigue State'); i_flevel=col('Fatigue Level')
    i_hpitch=col('Head Pitch'); i_dur=col('Shift Duration (hrs)')

    driver_name="–"; badge_id="–"; shift_name="–"; date_str="–"
    data_rows = []
    for r in rows[1:]:
        if not any(r): continue
        if driver_name=="–" and i_driver is not None and r[i_driver]:
            driver_name=str(r[i_driver]).strip()
        if badge_id=="–" and i_badge is not None and r[i_badge]:
            badge_id=str(r[i_badge]).strip()
        if shift_name=="–" and i_shift is not None and r[i_shift]:
            shift_name=str(r[i_shift]).strip()+" Shift"
        if date_str=="–" and i_date is not None and r[i_date]:
            date_str=str(r[i_date])
        t_str=str(r[i_time]) if i_time is not None and r[i_time] else ""
        d_str=str(r[i_date]) if i_date is not None and r[i_date] else ""
        data_rows.append({
            "datetime": f"{d_str}T{t_str}" if d_str and t_str else "",
            "dfri":       sf(r[i_dfri])    if i_dfri   is not None else 0,
            "ear":        sf(r[i_ear])     if i_ear    is not None else 0,
            "perclos":    sf(r[i_perclos]) if i_perclos is not None else 0,
            "mar":        sf(r[i_mar])     if i_mar    is not None else 0,
            "blink_rate": sf(r[i_brate])  if i_brate  is not None else 0,
            "total_blinks": si(r[i_blinks]) if i_blinks is not None else 0,
            "total_yawns":  si(r[i_yawns])  if i_yawns  is not None else 0,
            "total_micro":  si(r[i_micro])   if i_micro  is not None else 0,
            "alert_level":  si(r[i_alert])   if i_alert  is not None else 0,
            "fatigue_state": str(r[i_fstate]) if i_fstate is not None and r[i_fstate] else "",
            "head_pitch":  sf(r[i_hpitch]) if i_hpitch is not None else 0,
            "break_urgency": str(r[i_break]) if i_break is not None and r[i_break] else "None",
            "duration_hrs":  sf(r[i_dur])   if i_dur    is not None else 0,
        })
    return {"driver_name":driver_name,"badge_id":badge_id,"shift":shift_name,
            "date":date_str,"rows":data_rows,"total_rows":len(data_rows)}

def read_session(folder):
    csv_path=folder/"metrics.csv"; xlsx_path=folder/"fatigue_data.xlsx"
    if not csv_path.exists() and not xlsx_path.exists():
        return None

    xlsx = read_xlsx(folder)

    csv_rows=[]
    if csv_path.exists():
        try:
            with open(csv_path,newline='',encoding='utf-8',errors='replace') as f:
                for row in csv.DictReader(f): csv_rows.append(row)
        except Exception as e:
            print(f"  [WARN] {csv_path}: {e}")

    if xlsx and xlsx["total_rows"]>0:
        primary=xlsx["rows"]
        driver_name=xlsx["driver_name"]; badge_id=xlsx["badge_id"]; shift=xlsx["shift"]
        dts=[r["datetime"] for r in primary if r["datetime"]]
        start_dt=dts[0].replace("T"," ") if dts else "–"
        end_dt  =dts[-1].replace("T"," ") if dts else "–"
        dur_hrs =primary[-1]["duration_hrs"]
        mins=int(dur_hrs*60); secs=int((dur_hrs*3600)%60)
        duration=f"{mins}m {secs}s"
        total_rows=xlsx["total_rows"]
        if csv_rows:
            start_dt=csv_rows[0].get('datetime','').replace('T',' ') or start_dt
            end_dt  =csv_rows[-1].get('datetime','').replace('T',' ') or end_dt
            ds=sf(csv_rows[-1].get('session_time_seconds',0))
            if ds>0: duration=f"{int(ds//60)}m {int(ds%60)}s"
        dfri_v =[r["dfri"]       for r in primary]
        ear_v  =[r["ear"]        for r in primary]
        perc_v =[r["perclos"]    for r in primary]
        mar_v  =[r["mar"]        for r in primary]
        blink_v=[r["blink_rate"] for r in primary]
        pitch_v=[r["head_pitch"] for r in primary]
        total_blinks=primary[-1]["total_blinks"]
        total_yawns =primary[-1]["total_yawns"]
        total_micro =primary[-1]["total_micro"]
        alert_counts={0:0,1:0,2:0,3:0}
        for r in primary: alert_counts[min(r["alert_level"],3)]+=1
        break_none=sum(1 for r in primary if r["break_urgency"] in("None",""))
        break_mod =sum(1 for r in primary if "MODERATE" in str(r["break_urgency"]).upper())
        break_high=sum(1 for r in primary if "HIGH"     in str(r["break_urgency"]).upper())
        fl={"Normal":0,"Moderate":0,"Severe":0}
        for r in primary:
            st=r["fatigue_state"]
            if "Severe" in st:   fl["Severe"]  +=1
            elif "Moderate" in st: fl["Moderate"]+=1
            else:                  fl["Normal"]  +=1
        step=max(1,len(primary)//200); sampled=primary[::step]
        def tl(r):
            dt=r.get("datetime",""); t=dt.split("T")[1][:8] if "T" in dt else "–"; return t
        chart={"labels":[tl(r) for r in sampled],
               "dfri":[r["dfri"] for r in sampled],
               "ear":[r["ear"] for r in sampled],
               "perclos":[r["perclos"] for r in sampled],
               "blink_rate":[r["blink_rate"] for r in sampled],
               "mar":[r["mar"] for r in sampled],
               "head_pitch":[r["head_pitch"] for r in sampled]}
    elif csv_rows:
        driver_name="–"; badge_id="–"
        first,last=csv_rows[0],csv_rows[-1]
        start_dt=first.get('datetime','').replace('T',' ')
        end_dt  =last.get('datetime','').replace('T',' ')
        ds=sf(last.get('session_time_seconds',0))
        duration=f"{int(ds//60)}m {int(ds%60)}s"
        shift=detect_shift_from_hour(first.get('datetime',''))
        total_rows=len(csv_rows)
        dfri_v =[sf(r['dfri_score']) for r in csv_rows if r.get('dfri_score')]
        ear_v  =[sf(r['ear'])        for r in csv_rows if r.get('ear')]
        perc_v =[sf(r['perclos'])    for r in csv_rows if r.get('perclos')]
        mar_v  =[sf(r['mar'])        for r in csv_rows if r.get('mar')]
        blink_v=[sf(r['blink_rate']) for r in csv_rows if r.get('blink_rate')]
        pitch_v=[sf(r.get('head_pitch',0)) for r in csv_rows]
        total_blinks=si(last.get('total_blinks',0))
        total_yawns =si(last.get('total_yawns',0))
        total_micro =si(last.get('total_micro_sleeps',0))
        alert_counts={0:0,1:0,2:0,3:0}
        for r in csv_rows: alert_counts[min(si(r.get('alert_level',0)),3)]+=1
        break_none=break_mod=break_high=0
        fl={"Normal":0,"Moderate":0,"Severe":0}
        for r in csv_rows:
            st=r.get('fatigue_state','')
            if 'Severe' in st:   fl["Severe"]  +=1
            elif 'Moderate' in st: fl["Moderate"]+=1
            else:                  fl["Normal"]  +=1
        step=max(1,len(csv_rows)//200); sampled=csv_rows[::step]
        def tl2(r):
            t=sf(r.get('session_time_seconds',0)); return f"{int(t//60)}:{int(t%60):02d}"
        chart={"labels":[tl2(r) for r in sampled],
               "dfri":[sf(r.get('dfri_score')) for r in sampled],
               "ear":[sf(r.get('ear')) for r in sampled],
               "perclos":[sf(r.get('perclos')) for r in sampled],
               "blink_rate":[sf(r.get('blink_rate')) for r in sampled],
               "mar":[sf(r.get('mar')) for r in sampled],
               "head_pitch":[sf(r.get('head_pitch')) for r in sampled]}
    else:
        return None

    json_data={}
    for jf in sorted(folder.glob("*.json")):
        try:
            with open(jf,encoding='utf-8',errors='replace') as f:
                raw=json.load(f)
            json_data[jf.stem]={"_total_items":len(raw),"_preview":raw[:3]} if isinstance(raw,list) else raw
        except: pass

    for jd in json_data.values():
        if isinstance(jd,dict):
            driver_name=jd.get("driver_name") or jd.get("driver") or driver_name
            badge_id=str(jd.get("badge_id") or jd.get("badge") or badge_id)

    peak_dfri=round(max(dfri_v),1) if dfri_v else 0
    avg_dfri =round(avg(dfri_v),1)
    print(f"  ✔ {folder.name}  driver={driver_name}  peak_dfri={peak_dfri}")

    return {
        "session_id":folder.name,"shift":shift,"driver_name":driver_name,
        "badge_id":badge_id,"start_dt":start_dt,"end_dt":end_dt,"duration":duration,
        "total_rows":total_rows,"has_xlsx":xlsx is not None,
        "peak_dfri":peak_dfri,"avg_dfri":avg_dfri,
        "total_blinks":total_blinks,"total_yawns":total_yawns,"total_micro":total_micro,
        "avg_ear":round(avg(ear_v),4),"avg_blink_rate":round(avg(blink_v),2),
        "avg_perclos":round(avg(perc_v),4),"avg_mar":round(avg(mar_v),4),
        "alert_none":alert_counts[0],"alert_low":alert_counts[1],
        "alert_med":alert_counts[2],"alert_high":alert_counts[3],
        "break_none":break_none,"break_mod":break_mod,"break_high":break_high,
        "dfri_low":sum(1 for v in dfri_v if v<60),
        "dfri_med":sum(1 for v in dfri_v if 60<=v<80),
        "dfri_high":sum(1 for v in dfri_v if v>=80),
        "fl_normal":fl["Normal"],"fl_moderate":fl["Moderate"],"fl_severe":fl["Severe"],
        "json_data":json_data,"chart":chart,
        "chart_raw":{"dfri":dfri_v,"ear":ear_v,"perclos":perc_v,
                     "blink":blink_v,"pitch":pitch_v}
    }

def scan_all():
    if not BASE_DIR.exists(): return []
    result=[]
    for folder in sorted(BASE_DIR.iterdir()):
        if folder.is_dir():
            s=read_session(folder)
            if s: result.append(s)
    return result

def watcher_loop():
    global _sessions,_last_hash
    while True:
        try:
            new=scan_all()
            nh=hashlib.md5(json.dumps([s['session_id']+str(s['total_rows']) for s in new]).encode()).hexdigest()
            with _lock:
                if nh!=_last_hash:
                    _sessions=new; _last_hash=nh
                    print(f"  [{datetime.now().strftime('%H:%M:%S')}] Updated → {len(new)} session(s)")
        except Exception as e:
            print(f"  [WARN] Watcher: {e}")
        time.sleep(POLL_SECS)

DARK_BG  = colors.HexColor('#0a1628')
CYAN     = colors.HexColor('#00a8cc')
GREEN    = colors.HexColor('#007a50')
YELLOW   = colors.HexColor('#c07000')
RED      = colors.HexColor('#b02030')
BLUE     = colors.HexColor('#0a3d6b')
LIGHT_BG = colors.HexColor('#f0f7ff')
MID_BG   = colors.HexColor('#e0eef8')
BORDER   = colors.HexColor('#c0d8ee')
T_MUTED  = colors.HexColor('#4a7a9b')

def make_style(name, **kw):
    base = dict(fontName='Helvetica', fontSize=10, leading=14,
                textColor=colors.HexColor('#0d1b2a'), spaceAfter=4)
    base.update(kw)
    return ParagraphStyle(name, **base)

S_BODY    = make_style('body',   fontSize=9,  leading=14, alignment=TA_JUSTIFY)
S_BODY_SM = make_style('bodysm', fontSize=8,  leading=12)
S_TITLE   = make_style('title',  fontSize=20, fontName='Helvetica-Bold',
                        textColor=colors.white, leading=24, alignment=TA_LEFT)
S_SUBTITLE= make_style('sub',    fontSize=9,  textColor=colors.HexColor('#7ab8d4'),
                        leading=12, alignment=TA_LEFT)
S_SECTION = make_style('section',fontSize=8.5, fontName='Helvetica-Bold',
                        textColor=BLUE, leading=12, spaceAfter=6, spaceBefore=10)
S_LABEL   = make_style('label',  fontSize=7.5, textColor=T_MUTED,
                        fontName='Helvetica-Bold', leading=10)
S_CENTER  = make_style('center', alignment=TA_CENTER)
S_RIGHT   = make_style('right',  alignment=TA_RIGHT)

def mpl_line_chart(labels, values, color, title, ylabel="", w=90, h=55):
    """Render a matplotlib line chart and return a BytesIO PNG."""
    step = max(1, len(labels)//60)
    lx = labels[::step]; vx = values[::step]
    fig, ax = plt.subplots(figsize=(w/25.4, h/25.4), dpi=120)
    fig.patch.set_facecolor('#0d1e35')
    ax.set_facecolor('#0d1e35')
    ax.plot(range(len(vx)), vx, color=color, linewidth=1.2, solid_capstyle='round')
    ax.fill_between(range(len(vx)), vx, alpha=0.15, color=color)
    ax.set_xticks([]); ax.tick_params(axis='y', colors='#5a8fb0', labelsize=6)
    for sp in ax.spines.values(): sp.set_color('#1a3a5c')
    ax.yaxis.set_tick_params(width=0.5)
    ax.set_title(title, color='#7ab8d4', fontsize=7, pad=4, fontweight='bold')
    if ylabel: ax.set_ylabel(ylabel, color='#5a8fb0', fontsize=6)
    ax.grid(axis='y', color='#1a3a5c', linewidth=0.4, alpha=0.7)
    plt.tight_layout(pad=0.4)
    buf = io.BytesIO()
    plt.savefig(buf, format='png', bbox_inches='tight', facecolor=fig.get_facecolor())
    plt.close(fig)
    buf.seek(0)
    return buf

def mpl_bar_chart(labels, values, colors_list, title, w=90, h=55):
    fig, ax = plt.subplots(figsize=(w/25.4, h/25.4), dpi=120)
    fig.patch.set_facecolor('#0d1e35')
    ax.set_facecolor('#0d1e35')
    bars = ax.bar(labels, values, color=colors_list, edgecolor='none', width=0.55)
    for bar, v in zip(bars, values):
        ax.text(bar.get_x()+bar.get_width()/2, bar.get_height()+max(values)*0.02,
                str(v), ha='center', va='bottom', color='#e0f4ff', fontsize=7, fontweight='bold')
    ax.set_xticks(range(len(labels)))
    ax.set_xticklabels(labels, color='#7ab8d4', fontsize=6.5)
    ax.tick_params(axis='y', colors='#5a8fb0', labelsize=6)
    for sp in ax.spines.values(): sp.set_color('#1a3a5c')
    ax.set_title(title, color='#7ab8d4', fontsize=7, pad=4, fontweight='bold')
    ax.grid(axis='y', color='#1a3a5c', linewidth=0.4, alpha=0.6)
    plt.tight_layout(pad=0.4)
    buf = io.BytesIO()
    plt.savefig(buf, format='png', bbox_inches='tight', facecolor=fig.get_facecolor())
    plt.close(fig)
    buf.seek(0)
    return buf

def mpl_donut(values, colors_list, labels, center_text, w=55, h=55):
    fig, ax = plt.subplots(figsize=(w/25.4, h/25.4), dpi=120)
    fig.patch.set_facecolor('#0d1e35')
    ax.set_facecolor('#0d1e35')
    wedge_props = dict(width=0.45, edgecolor='#0d1e35', linewidth=1.5)
    ax.pie(values, colors=colors_list, wedgeprops=wedge_props, startangle=90)
    ax.text(0, 0.1, center_text, ha='center', va='center',
            color='#e0f4ff', fontsize=11, fontweight='bold')
    ax.text(0, -0.2, 'Total', ha='center', va='center', color='#5a8fb0', fontsize=6)
    plt.tight_layout(pad=0.2)
    buf = io.BytesIO()
    plt.savefig(buf, format='png', bbox_inches='tight', facecolor=fig.get_facecolor())
    plt.close(fig)
    buf.seek(0)
    return buf

def generate_conclusions(s):
    risk = 'HIGH' if s['peak_dfri']>=80 else 'MODERATE' if s['peak_dfri']>=60 else 'LOW'
    total_alerts = s['alert_low']+s['alert_med']+s['alert_high']
    fl_total = max(s['fl_normal']+s['fl_moderate']+s['fl_severe'],1)
    sev_pct  = round(s['fl_severe']/fl_total*100)
    mod_pct  = round(s['fl_moderate']/fl_total*100)
    norm_pct = round(s['fl_normal']/fl_total*100)

    if risk=='LOW':
        p1=(f"The session recorded for driver {s['driver_name']} (Badge: {s['badge_id']}) during "
            f"the {s['shift']} presents an overall LOW fatigue risk profile. The Peak Driver Fatigue "
            f"Risk Index (DFRI) of {s['peak_dfri']}/100 and an average of {s['avg_dfri']}/100 indicate "
            f"that the driver maintained acceptable alertness levels throughout the monitored period.")
    elif risk=='MODERATE':
        p1=(f"The session recorded for driver {s['driver_name']} (Badge: {s['badge_id']}) during "
            f"the {s['shift']} presents a MODERATE fatigue risk profile. The Peak DFRI of "
            f"{s['peak_dfri']}/100 signals elevated fatigue at certain intervals, warranting "
            f"supervisory attention and scheduled rest breaks.")
    else:
        p1=(f"The session recorded for driver {s['driver_name']} (Badge: {s['badge_id']}) during "
            f"the {s['shift']} presents a HIGH fatigue risk that warrants urgent intervention. "
            f"The Peak DFRI of {s['peak_dfri']}/100 exceeds safe operational thresholds and the "
            f"driver should not continue operating without a mandatory rest break.")

    p2=(f"Eye tracking metrics reveal an average Eye Aspect Ratio (EAR) of {s['avg_ear']} and "
        f"an average PERCLOS of {s['avg_perclos']}. A total of {s['total_blinks']} blinks were "
        f"recorded at an average rate of {s['avg_blink_rate']} blinks/min. "
        + ("The below-average blink rate is a clinical indicator of drowsiness and reduced visual attention."
           if s['avg_blink_rate']<10 else "Blink rates remained within acceptable ranges during most of the session."))

    p3=(f"The session captured {s['total_yawns']} yawn event(s) and {s['total_micro']} micro-sleep "
        f"episode(s). "
        + (f"Micro-sleep episodes are particularly concerning as they represent brief unconscious lapses "
           f"in awareness — even a single episode at operational speed constitutes a serious safety risk. "
           if s['total_micro']>0 else "No micro-sleep episodes were detected, which is a positive indicator. ")
        + f"A total of {total_alerts} alerts were triggered ({s['alert_high']} high, {s['alert_med']} medium, "
        + f"{s['alert_low']} low). Fatigue states were distributed as: Normal {norm_pct}%, "
        + f"Moderate {mod_pct}%, Severe {sev_pct}%.")

    if risk=='LOW':
        p4=("Based on the analysis, the driver performed safely for this session. Continued monitoring "
            "is recommended as part of standard operational protocol. Fleet management should maintain "
            "regular review cycles to detect any emerging fatigue patterns across sessions.")
    elif risk=='MODERATE':
        p4=("It is recommended that the driver take a scheduled break and be reassessed before continuing "
            "operations. Fleet management should review the shift scheduling for this driver and consider "
            "reducing consecutive driving hours until fatigue levels normalise.")
    else:
        p4=("Immediate operational suspension is strongly recommended. Fleet management must intervene "
            "and ensure a minimum of 8 hours rest before this driver resumes any duties. A formal fatigue "
            "incident report should be filed and reviewed by safety personnel.")
    return [p1, p2, p3, p4]

def generate_recommendations(s):
    risk='HIGH' if s['peak_dfri']>=80 else 'MODERATE' if s['peak_dfri']>=60 else 'LOW'
    recs=[]
    if risk=='HIGH' or s['total_micro']>0:
        recs.append(("Mandatory Rest Break",
                     "Driver must take an immediate break of at least 30 minutes. "
                     "Do not allow continuation of operations until fatigue levels are reassessed."))
    elif risk=='MODERATE' or s.get('break_mod',0)>0:
        recs.append(("Short Break Suggested",
                     "Schedule a 10-15 minute rest break within the next 20 minutes "
                     "to prevent further fatigue escalation."))
    else:
        recs.append(("Continue Monitoring",
                     "Driver performance is within acceptable limits. Maintain standard "
                     "real-time monitoring protocols throughout the remainder of the shift."))
    if s['avg_blink_rate']<10:
        recs.append(("Reduce Eye Strain",
                     "Low blink rate detected. Encourage the driver to consciously blink more "
                     "frequently and reduce cockpit/cabin glare if applicable."))
    else:
        recs.append(("Hydration Reminder",
                     "Ensure the driver remains well hydrated. Dehydration is a known contributor "
                     "to cognitive fatigue and reduced situational awareness."))
    if s['total_yawns']>=3:
        recs.append(("Ventilation Check",
                     "Elevated yawning frequency may indicate poor cabin ventilation or elevated CO2. "
                     "Increase fresh air intake or reduce cabin temperature."))
    else:
        recs.append(("Shift Scheduling Review",
                     "Evaluate shift schedules to ensure adequate pre-shift rest and compliance "
                     "with hours-of-service regulations."))
    recs.append(("Monitor Continuously",
                 "All operational sessions must remain under real-time AI-assisted eye fatigue "
                 "monitoring for the full duration of the shift."))
    return recs[:4]

def _risk_color_hex(risk):
    return '#b02030' if risk=='HIGH' else '#c07000' if risk=='MODERATE' else '#007a50'

def _risk_bg_hex(risk):
    return '#ffe0e5' if risk=='HIGH' else '#fff3cc' if risk=='MODERATE' else '#d4f0e8'

def build_pdf(s):
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4,
                            leftMargin=14*mm, rightMargin=14*mm,
                            topMargin=10*mm, bottomMargin=12*mm)
    W = A4[0] - 28*mm
    story = []

    risk  = 'HIGH' if s['peak_dfri']>=80 else 'MODERATE' if s['peak_dfri']>=60 else 'LOW'
    r_col = RED if risk=='HIGH' else YELLOW if risk=='MODERATE' else GREEN
    r_hex = _risk_color_hex(risk)
    r_bg  = _risk_bg_hex(risk)
    total_alerts = s['alert_low']+s['alert_med']+s['alert_high']
    fl_total = max(s['fl_normal']+s['fl_moderate']+s['fl_severe'],1)
    now   = datetime.now()

    hdr_left = Paragraph(
        '<font color="#00e5ff" face="Helvetica-Bold" size="18">DRIVER FATIGUE</font> '
        '<font color="#ffffff" face="Helvetica-Bold" size="18">MONITORING REPORT</font><br/>'
        '<font color="#7ab8d4" size="8">Eye Fatigue Detection Dashboard  ·  Session Analytics</font>',
        make_style('hl', leading=24))
    hdr_right = Paragraph(
        f'<font color="#7ab8d4" size="8">Date: </font>'
        f'<font color="#e0f4ff" size="8"><b>{now.strftime("%d %b %Y")}</b></font><br/>'
        f'<font color="#7ab8d4" size="8">Time: </font>'
        f'<font color="#e0f4ff" size="8"><b>{s["start_dt"][-8:-3] if len(s["start_dt"])>8 else now.strftime("%H:%M")}</b></font><br/>'
        f'<font color="#7ab8d4" size="8">Report generated: </font>'
        f'<font color="#00ff9d" size="8"><b>{now.strftime("%H:%M")}</b></font>',
        make_style('hr2', alignment=TA_RIGHT, leading=13))

    dur_badge = Paragraph(
        f'<font color="#00e5ff" size="7" face="Helvetica-Bold">⏱  DURATION: {s["duration"]}</font>',
        make_style('dur', alignment=TA_RIGHT, leading=10,
                   backColor=colors.HexColor('#1a0038'), textColor=colors.HexColor('#00e5ff')))

    hdr_t = Table([[hdr_left, hdr_right]], colWidths=[W*0.65, W*0.35])
    hdr_t.setStyle(TableStyle([
        ('BACKGROUND',(0,0),(-1,-1), DARK_BG),
        ('TOPPADDING',(0,0),(-1,-1),14),('BOTTOMPADDING',(0,0),(-1,-1),10),
        ('LEFTPADDING',(0,0),(0,-1),16),('RIGHTPADDING',(-1,0),(-1,-1),16),
        ('VALIGN',(0,0),(-1,-1),'MIDDLE'),
    ]))
    story.append(hdr_t)

    subtitle_data = [[
        Paragraph(
            '<font color="#7ab8d4" size="7.5">● System: Real-Time AI  ● Confidence: 96.8%  '
            '● Classification: OPERATIONAL REPORT</font>',
            make_style('sub2', alignment=TA_LEFT, leading=11)),
        dur_badge,
    ]]
    sub_t = Table(subtitle_data, colWidths=[W*0.65, W*0.35])
    sub_t.setStyle(TableStyle([
        ('BACKGROUND',(0,0),(-1,-1), colors.HexColor('#0d1f38')),
        ('TOPPADDING',(0,0),(-1,-1),5),('BOTTOMPADDING',(0,0),(-1,-1),5),
        ('LEFTPADDING',(0,0),(0,-1),16),('RIGHTPADDING',(-1,0),(-1,-1),16),
        ('VALIGN',(0,0),(-1,-1),'MIDDLE'),
    ]))
    story.append(sub_t)
    story.append(Spacer(1, 8))

    def section_hdr(text, color_hex='#0a3d6b'):
        return [
            Table([[Paragraph(f'<font color="#ffffff" size="8" face="Helvetica-Bold">● {text.upper()}</font>',
                              make_style('sh', leading=12))]],
                  colWidths=[W],
                  style=TableStyle([
                      ('BACKGROUND',(0,0),(-1,-1), colors.HexColor(color_hex)),
                      ('TOPPADDING',(0,0),(-1,-1),5),('BOTTOMPADDING',(0,0),(-1,-1),5),
                      ('LEFTPADDING',(0,0),(-1,-1),10),
                  ])),
            Spacer(1,4),
        ]

    story.extend(section_hdr("Session Overview", '#0a2a4a'))

    def info_cell(label, value, val_color='#0d1b2a'):
        return Paragraph(
            f'<font size="6.5" color="#4a7a9b">{label}</font><br/>'
            f'<font size="8.5" color="{val_color}" face="Helvetica-Bold">{value}</font>',
            make_style('ic', leading=14, alignment=TA_LEFT))

    info_row1 = [
        info_cell("DRIVER NAME",  s['driver_name'], '#0d1b2a'),
        info_cell("BADGE ID",     s['badge_id'],     '#1a5090'),
        info_cell("SHIFT",        s['shift'],        '#007a50'),
        info_cell("SESSION ID",   s['session_id'],   '#1a5090'),
        info_cell("SESSION START",s['start_dt'],     '#0d1b2a'),
        info_cell("SESSION END",  s['end_dt'],       '#0d1b2a'),
    ]
    info_row2 = [
        info_cell("DURATION",     s['duration'],     '#007a50'),
        info_cell("DATA SOURCE",  'CSV + XLSX' if s['has_xlsx'] else 'CSV', '#1a5090'),
        info_cell("TOTAL ROWS",   f"{s['total_rows']:,}", '#1a5090'),
        info_cell("RISK LEVEL",   risk,              r_hex),
        info_cell("PEAK DFRI",    f"{s['peak_dfri']}/100", r_hex),
        info_cell("AVG DFRI",     f"{s['avg_dfri']}/100",  '#0a3d6b'),
    ]
    info_t = Table([info_row1, info_row2], colWidths=[W/6]*6)
    info_t.setStyle(TableStyle([
        ('BACKGROUND',(0,0),(-1,-1), LIGHT_BG),
        ('BACKGROUND',(0,0),(-1,0),  colors.HexColor('#e8f4fc')),
        ('BOX',(0,0),(-1,-1),0.6, BORDER),
        ('INNERGRID',(0,0),(-1,-1),0.3,BORDER),
        ('TOPPADDING',(0,0),(-1,-1),7),('BOTTOMPADDING',(0,0),(-1,-1),7),
        ('LEFTPADDING',(0,0),(-1,-1),9),('RIGHTPADDING',(0,0),(-1,-1),9),
        ('VALIGN',(0,0),(-1,-1),'TOP'),
    ]))
    story.append(info_t)
    story.append(Spacer(1, 8))

    story.extend(section_hdr("Key Performance Indicators", '#0a2a4a'))

    def kpi_tile(icon, label, value, unit, sub, tile_bg, val_hex):
        return Paragraph(
            f'<font size="16">{icon}</font><br/>'
            f'<font size="6.5" color="#4a7a9b">{label}</font><br/>'
            f'<font size="22" color="{val_hex}" face="Helvetica-Bold">{value}</font>'
            f'<font size="8" color="#6a9ab0"> {unit}</font><br/>'
            f'<font size="7" color="#5a7a8a">{sub}</font>',
            make_style('kpt', alignment=TA_CENTER, leading=18, backColor=colors.HexColor(tile_bg)))

    risk_sub = f"{'⚠ URGENT' if risk=='HIGH' else '⚡ Elevated' if risk=='MODERATE' else '✓ Safe'} — {risk} Risk"
    micro_sub = f"{'⚠ Critical Event' if s['total_micro']>0 else '✓ No Episodes Detected'}"
    alert_sub = f"H:{s['alert_high']} · M:{s['alert_med']} · L:{s['alert_low']}"
    yawn_sub  = f"{'⚡ Elevated Yawning' if s['total_yawns']>=3 else '✓ Within Normal Range'}"

    kpi_data = [[
        kpi_tile('📊','PEAK DFRI SCORE',    s['peak_dfri'], '/ 100', risk_sub,   '#f5faff', r_hex),
        kpi_tile('📈','AVERAGE DFRI',       s['avg_dfri'],  '/ 100', f"Avg across {s['total_rows']:,} readings", '#f5faff', '#0a3d6b'),
        kpi_tile('👁','TOTAL BLINKS',       s['total_blinks'],'blinks',f"Rate: {s['avg_blink_rate']}/min",'#f5faff','#0055aa'),
        kpi_tile('😮','TOTAL YAWNS',        s['total_yawns'], 'yawns', yawn_sub, '#f5faff', '#c07000' if s['total_yawns']>=3 else '#0a3d6b'),
        kpi_tile('😴','MICRO-SLEEPS',       s['total_micro'], 'eps',   micro_sub,'#fff5f7' if s['total_micro']>0 else '#f5fffa',
                 '#b02030' if s['total_micro']>0 else '#007a50'),
        kpi_tile('⚠','TOTAL ALERTS',       total_alerts, '',         alert_sub,
                 '#fff5f7' if total_alerts>100 else '#fffdf0' if total_alerts>50 else '#f5faff',
                 '#b02030' if total_alerts>100 else '#c07000' if total_alerts>50 else '#0a3d6b'),
    ]]
    kpi_t = Table(kpi_data, colWidths=[W/6]*6)
    kpi_t.setStyle(TableStyle([
        ('BOX',(0,0),(-1,-1),0.6,BORDER),('INNERGRID',(0,0),(-1,-1),0.5,BORDER),
        ('TOPPADDING',(0,0),(-1,-1),10),('BOTTOMPADDING',(0,0),(-1,-1),10),
        ('VALIGN',(0,0),(-1,-1),'MIDDLE'),
    ]))
    story.append(kpi_t)
    story.append(Spacer(1, 8))

    story.extend(section_hdr("DFRI & Eye Metrics Over Time", '#0a2a4a'))

    labels = s['chart']['labels']
    img_dfri    = mpl_line_chart(labels, s['chart']['dfri'],       '#00d4ff', 'DFRI Score Over Time',  w=88, h=56)
    img_blink   = mpl_line_chart(labels, s['chart']['blink_rate'], '#00ff9d', 'Blink Rate (blinks/min)',w=88,h=56)
    img_ear     = mpl_line_chart(labels, s['chart']['ear'],        '#ff8c42', 'EAR (Eye Aspect Ratio)',w=88, h=56)
    img_perclos = mpl_line_chart(labels, s['chart']['perclos'],    '#bf7fff', 'PERCLOS (%)',           w=88, h=56)

    cw = W/4 - 2*mm
    lbl_row = [[
        Paragraph('<font color="#00d4ff" size="7" face="Helvetica-Bold">▶ DFRI SCORE</font><br/>'
                  '<font color="#5a8fb0" size="6.5">Driver Fatigue Risk Index over session time</font>',
                  make_style('cl', leading=11, alignment=TA_CENTER)),
        Paragraph('<font color="#00ff9d" size="7" face="Helvetica-Bold">▶ BLINK RATE</font><br/>'
                  '<font color="#5a8fb0" size="6.5">Blinks per minute — lower = more fatigue</font>',
                  make_style('cl2', leading=11, alignment=TA_CENTER)),
        Paragraph('<font color="#ff8c42" size="7" face="Helvetica-Bold">▶ EAR (Eye Aspect Ratio)</font><br/>'
                  '<font color="#5a8fb0" size="6.5">Eye openness indicator — drops signal drowsiness</font>',
                  make_style('cl3', leading=11, alignment=TA_CENTER)),
        Paragraph('<font color="#bf7fff" size="7" face="Helvetica-Bold">▶ PERCLOS</font><br/>'
                  '<font color="#5a8fb0" size="6.5">% time eyes closed — key fatigue metric</font>',
                  make_style('cl4', leading=11, alignment=TA_CENTER)),
    ]]
    chart_row1 = [[RLImage(img_dfri, width=cw, height=cw*0.64),
                   RLImage(img_blink, width=cw, height=cw*0.64),
                   RLImage(img_ear,   width=cw, height=cw*0.64),
                   RLImage(img_perclos,width=cw,height=cw*0.64)]]
    ct_labels = Table(lbl_row, colWidths=[cw]*4)
    ct_labels.setStyle(TableStyle([
        ('BACKGROUND',(0,0),(-1,-1),colors.HexColor('#f0f7ff')),
        ('BOX',(0,0),(-1,-1),0.4,BORDER),('INNERGRID',(0,0),(-1,-1),0.3,BORDER),
        ('TOPPADDING',(0,0),(-1,-1),5),('BOTTOMPADDING',(0,0),(-1,-1),4),
    ]))
    ct1 = Table(chart_row1, colWidths=[cw]*4)
    ct1.setStyle(TableStyle([
        ('BOX',(0,0),(-1,-1),0.5,BORDER),('INNERGRID',(0,0),(-1,-1),0.3,BORDER),
        ('LEFTPADDING',(0,0),(-1,-1),2),('RIGHTPADDING',(0,0),(-1,-1),2),
        ('TOPPADDING',(0,0),(-1,-1),2),('BOTTOMPADDING',(0,0),(-1,-1),2),
    ]))
    story.append(ct_labels)
    story.append(ct1)
    story.append(Spacer(1, 8))

    story.extend(section_hdr("Alert & Event Analysis", '#0a2a4a'))

    img_alerts   = mpl_bar_chart(
        ['No Alert','Low','Medium','High'],
        [s['alert_none'],s['alert_low'],s['alert_med'],s['alert_high']],
        ['#007a50','#2255cc','#c07000','#b02030'], 'Alert Level Distribution', w=88, h=58)
    img_events   = mpl_bar_chart(
        ['Blinks','Yawns','Micro-Sleeps'],
        [s['total_blinks'],s['total_yawns'],s['total_micro']],
        ['#2255cc','#c07000','#b02030'], 'Events Summary', w=88, h=58)
    img_dfridist = mpl_bar_chart(
        ['Low (<60)','Med (60-80)','High (80+)'],
        [s['dfri_low'],s['dfri_med'],s['dfri_high']],
        ['#007a50','#c07000','#b02030'], 'DFRI Risk Distribution', w=88, h=58)
    img_head     = mpl_line_chart(labels, s['chart']['head_pitch'], '#ffd600',
                                  'Head Pitch (degrees)', w=88, h=58)

    def alert_summary_cell(label, count, bg_hex, fg_hex, icon):
        return Paragraph(
            f'<font size="22" face="Helvetica-Bold" color="{fg_hex}">{count}</font><br/>'
            f'<font size="7" color="{fg_hex}">{icon}  {label}</font>',
            make_style('asc', alignment=TA_CENTER, leading=22))

    ab_data = [[
        alert_summary_cell("No Alert",  s['alert_none'], '#d4f0e8', '#005533', '✓'),
        alert_summary_cell("Low Alert", s['alert_low'],  '#dde8ff', '#003388', '🔵'),
        alert_summary_cell("Med Alert", s['alert_med'],  '#fff3cc', '#664400', '🟡'),
        alert_summary_cell("High Alert",s['alert_high'], '#ffe0e5', '#880022', '🔴'),
    ]]
    ab_t = Table(ab_data, colWidths=[W/4]*4)
    ab_t.setStyle(TableStyle([
        ('BACKGROUND',(0,0),(0,0),colors.HexColor('#d4f0e8')),
        ('BACKGROUND',(1,0),(1,0),colors.HexColor('#dde8ff')),
        ('BACKGROUND',(2,0),(2,0),colors.HexColor('#fff3cc')),
        ('BACKGROUND',(3,0),(3,0),colors.HexColor('#ffe0e5')),
        ('BOX',(0,0),(-1,-1),0.6,BORDER),('INNERGRID',(0,0),(-1,-1),0.5,BORDER),
        ('TOPPADDING',(0,0),(-1,-1),9),('BOTTOMPADDING',(0,0),(-1,-1),9),
        ('VALIGN',(0,0),(-1,-1),'MIDDLE'),
    ]))
    story.append(ab_t)
    story.append(Spacer(1, 5))

    ev_lbl_row = [[
        Paragraph('<font color="#4a9eff" size="7" face="Helvetica-Bold">▶ ALERT DISTRIBUTION</font>',
                  make_style('el1', leading=10, alignment=TA_CENTER)),
        Paragraph('<font color="#ffd600" size="7" face="Helvetica-Bold">▶ EVENTS SUMMARY</font>',
                  make_style('el2', leading=10, alignment=TA_CENTER)),
        Paragraph('<font color="#00ff9d" size="7" face="Helvetica-Bold">▶ DFRI RISK DISTRIBUTION</font>',
                  make_style('el3', leading=10, alignment=TA_CENTER)),
        Paragraph('<font color="#ffd600" size="7" face="Helvetica-Bold">▶ HEAD PITCH OVER TIME</font>',
                  make_style('el4', leading=10, alignment=TA_CENTER)),
    ]]
    cw2 = W/4 - 2*mm
    chart_row2 = [[RLImage(img_alerts,   width=cw2, height=cw2*0.68),
                   RLImage(img_events,   width=cw2, height=cw2*0.68),
                   RLImage(img_dfridist, width=cw2, height=cw2*0.68),
                   RLImage(img_head,     width=cw2, height=cw2*0.68)]]
    ev_lbl_t = Table(ev_lbl_row, colWidths=[cw2]*4)
    ev_lbl_t.setStyle(TableStyle([
        ('BACKGROUND',(0,0),(-1,-1),colors.HexColor('#f0f7ff')),
        ('BOX',(0,0),(-1,-1),0.4,BORDER),('INNERGRID',(0,0),(-1,-1),0.3,BORDER),
        ('TOPPADDING',(0,0),(-1,-1),4),('BOTTOMPADDING',(0,0),(-1,-1),4),
    ]))
    ct2 = Table(chart_row2, colWidths=[cw2]*4)
    ct2.setStyle(TableStyle([
        ('BOX',(0,0),(-1,-1),0.5,BORDER),('INNERGRID',(0,0),(-1,-1),0.3,BORDER),
        ('LEFTPADDING',(0,0),(-1,-1),2),('RIGHTPADDING',(0,0),(-1,-1),2),
        ('TOPPADDING',(0,0),(-1,-1),2),('BOTTOMPADDING',(0,0),(-1,-1),2),
    ]))
    story.append(ev_lbl_t)
    story.append(ct2)
    story.append(Spacer(1, 8))

    story.extend(section_hdr("Fatigue State & Eye Metrics Summary", '#0a2a4a'))

    def bar_row(label, val, total, col_hex):
        pct_v = round(val/max(total,1)*100)
        return [
            Paragraph(label, make_style('brl',fontSize=8,leading=11)),
            Paragraph(f"<font color='{col_hex}'><b>{pct_v}%</b></font>  "
                      f"<font size='7' color='#6a9ab0'>({val:,} rows)</font>",
                      make_style('brv',fontSize=8,leading=11)),
        ]

    state_data = [
        [Paragraph("<b>Fatigue State</b>", S_LABEL), Paragraph("<b>Distribution</b>", S_LABEL)],
        bar_row("✅  Normal",   s['fl_normal'],   fl_total, "#007a50"),
        bar_row("⚡  Moderate", s['fl_moderate'], fl_total, "#c07000"),
        bar_row("🔴  Severe",   s['fl_severe'],   fl_total, "#b02030"),
    ]
    metrics_data = [
        [Paragraph("<b>Metric</b>", S_LABEL), Paragraph("<b>Value</b>", S_LABEL)],
        [Paragraph("Avg EAR (Eye Openness)",  S_BODY_SM), Paragraph(f"<b>{s['avg_ear']}</b>", S_BODY_SM)],
        [Paragraph("Avg PERCLOS (%)",          S_BODY_SM), Paragraph(f"<b>{s['avg_perclos']}</b>", S_BODY_SM)],
        [Paragraph("Avg MAR (Mouth Aspect Ratio)", S_BODY_SM), Paragraph(f"<b>{s['avg_mar']}</b>", S_BODY_SM)],
        [Paragraph("Avg Blink Rate",           S_BODY_SM), Paragraph(f"<b>{s['avg_blink_rate']}/min</b>", S_BODY_SM)],
        [Paragraph("Break Urgency — Moderate", S_BODY_SM), Paragraph(f"<b>{s.get('break_mod',0)}</b>", S_BODY_SM)],
        [Paragraph("Break Urgency — High",     S_BODY_SM), Paragraph(f"<b>{s.get('break_high',0)}</b>", S_BODY_SM)],
    ]

    st_t = Table(state_data, colWidths=[W*0.22, W*0.27])
    st_t.setStyle(TableStyle([
        ('BACKGROUND',(0,0),(-1,0),MID_BG),
        ('ROWBACKGROUNDS',(0,1),(-1,-1),[LIGHT_BG,colors.HexColor('#f8fcff')]),
        ('BOX',(0,0),(-1,-1),0.5,BORDER),('INNERGRID',(0,0),(-1,-1),0.3,BORDER),
        ('TOPPADDING',(0,0),(-1,-1),6),('BOTTOMPADDING',(0,0),(-1,-1),6),
        ('LEFTPADDING',(0,0),(-1,-1),9),('RIGHTPADDING',(0,0),(-1,-1),9),
    ]))

    mt_t = Table(metrics_data, colWidths=[W*0.26, W*0.23])
    mt_t.setStyle(TableStyle([
        ('BACKGROUND',(0,0),(-1,0),MID_BG),
        ('ROWBACKGROUNDS',(0,1),(-1,-1),[LIGHT_BG,colors.HexColor('#f8fcff')]),
        ('BOX',(0,0),(-1,-1),0.5,BORDER),('INNERGRID',(0,0),(-1,-1),0.3,BORDER),
        ('TOPPADDING',(0,0),(-1,-1),6),('BOTTOMPADDING',(0,0),(-1,-1),6),
        ('LEFTPADDING',(0,0),(-1,-1),9),('RIGHTPADDING',(0,0),(-1,-1),9),
    ]))

    two_col = Table([[st_t, '', mt_t]], colWidths=[W*0.49, W*0.02, W*0.49])
    two_col.setStyle(TableStyle([('VALIGN',(0,0),(-1,-1),'TOP')]))
    story.append(two_col)
    story.append(Spacer(1, 10))

    story.extend(section_hdr("Conclusions & Analysis", '#0a1e38'))

    paras = generate_conclusions(s)
    exec_box = Table(
        [[Paragraph(
            f'<font size="9" color="#0a2a4a" face="Helvetica-Bold">EXECUTIVE SUMMARY  ·  '
            f'<font color="{r_hex}">RISK LEVEL: {risk}</font>  ·  '
            f'SESSION: {s["session_id"]}</font>',
            make_style('exs', leading=13))]],
        colWidths=[W])
    exec_box.setStyle(TableStyle([
        ('BACKGROUND',(0,0),(-1,-1),colors.HexColor(r_bg)),
        ('BOX',(0,0),(-1,-1),1.0,colors.HexColor(r_hex)),
        ('TOPPADDING',(0,0),(-1,-1),7),('BOTTOMPADDING',(0,0),(-1,-1),7),
        ('LEFTPADDING',(0,0),(-1,-1),12),
    ]))
    story.append(exec_box)
    story.append(Spacer(1,5))

    para_labels = ["Overview", "Eye Tracking Analysis", "Event & Alert Assessment", "Operational Recommendation"]
    conc_rows = []
    for i, (lbl, para) in enumerate(zip(para_labels, paras)):
        bg = colors.HexColor('#f0f7ff') if i%2==0 else LIGHT_BG
        conc_rows.append([
            Paragraph(f'<font size="7.5" face="Helvetica-Bold" color="#0a3d6b">{lbl}</font>',
                      make_style(f'cl{i}', leading=11)),
            Paragraph(para, S_BODY),
        ])
    conc_t = Table(conc_rows, colWidths=[W*0.18, W*0.82])
    conc_t.setStyle(TableStyle([
        ('BOX',(0,0),(-1,-1),0.8,colors.HexColor('#0a3d6b')),
        ('INNERGRID',(0,0),(-1,-1),0.3,BORDER),
        ('ROWBACKGROUNDS',(0,0),(-1,-1),[colors.HexColor('#f0f7ff'),LIGHT_BG]),
        ('BACKGROUND',(0,0),(0,-1),colors.HexColor('#e0eef8')),
        ('LEFTPADDING',(0,0),(-1,-1),10),('RIGHTPADDING',(0,0),(-1,-1),10),
        ('TOPPADDING',(0,0),(-1,-1),8),('BOTTOMPADDING',(0,0),(-1,-1),8),
        ('VALIGN',(0,0),(-1,-1),'TOP'),
    ]))
    story.append(conc_t)
    story.append(Spacer(1, 10))

    story.extend(section_hdr("Recommendations", '#0a1e38'))

    recs = generate_recommendations(s)
    rec_icons = ['🛑' if risk=='HIGH' else '☕' if risk=='MODERATE' else '✅',
                 '💧', '🪟', '📡']
    rec_cells = []
    for i, (rtitle, desc) in enumerate(recs):
        icon = rec_icons[i] if i < len(rec_icons) else '●'
        rec_cells.append(Table(
            [[Paragraph(f'<font size="14">{icon}</font>  '
                        f'<font size="9" face="Helvetica-Bold" color="#0a2a4a">{rtitle}</font>',
                        make_style('rt', leading=16)),],
             [Paragraph(f'<font size="8" color="#2a5068">{desc}</font>',
                        make_style('rd', leading=13))]],
            colWidths=[W*0.47],
            style=TableStyle([
                ('BACKGROUND',(0,0),(-1,-1),colors.HexColor('#f0faff')),
                ('BOX',(0,0),(-1,-1),0.5,BORDER),
                ('TOPPADDING',(0,0),(-1,-1),8),('BOTTOMPADDING',(0,0),(-1,-1),8),
                ('LEFTPADDING',(0,0),(-1,-1),10),('RIGHTPADDING',(0,0),(-1,-1),10),
            ])))

    if len(rec_cells) >= 4:
        rec_data = [[rec_cells[0], rec_cells[1]], [rec_cells[2], rec_cells[3]]]
    else:
        rec_data = [[c] for c in rec_cells]
    rec_t = Table(rec_data, colWidths=[W*0.495, W*0.495], hAlign='CENTER',
                  spaceBefore=0, spaceAfter=0)
    rec_t.setStyle(TableStyle([
        ('TOPPADDING',(0,0),(-1,-1),4),('BOTTOMPADDING',(0,0),(-1,-1),4),
        ('LEFTPADDING',(0,0),(-1,-1),3),('RIGHTPADDING',(0,0),(-1,-1),3),
    ]))
    story.append(rec_t)
    story.append(Spacer(1, 12))

    story.append(HRFlowable(width=W, thickness=1.0, color=colors.HexColor('#0a3d6b')))
    story.append(Spacer(1, 4))
    footer_data = [[
        Paragraph(
            f'<font size="7.5" color="#0a3d6b"><b>Eye Fatigue Detection System</b>  ·  '
            f'Real-Time AI Monitoring  ·  Report ID: <b>{s["session_id"]}-RPT</b></font>',
            make_style('ft1', leading=11)),
        Paragraph(
            f'<font size="7.5" color="#4a7a9b">Generated: <b>{now.strftime("%d %b %Y %H:%M")}</b>  ·  '
            f'Confidence: <b>96.8%</b>  ·  CONFIDENTIAL — FOR AUTHORIZED USE ONLY</font>',
            make_style('ft2', fontSize=7.5, alignment=TA_RIGHT, leading=11)),
    ]]
    ft = Table(footer_data, colWidths=[W*0.55, W*0.45])
    ft.setStyle(TableStyle([
        ('TOPPADDING',(0,0),(-1,-1),3),('BOTTOMPADDING',(0,0),(-1,-1),0),
    ]))
    story.append(ft)

    doc.build(story)
    buf.seek(0)
    return buf.read()

DASHBOARD_HTML = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"/><meta name="viewport" content="width=device-width,initial-scale=1"/>
<title>Eye Fatigue Detection Dashboard</title>
<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js"></script>
<style>
@import url('https://fonts.googleapis.com/css2?family=Orbitron:wght@400;700;900&family=Share+Tech+Mono&family=Rajdhani:wght@300;400;600;700&display=swap');
:root{--bg:#060d1a;--card:#0f1e36;--border:#1a3a5c;--cyan:#00e5ff;--green:#00ff9d;--yellow:#ffd600;--red:#ff3d6b;--orange:#ff8c42;--purple:#bf7fff;--t1:#e0f4ff;--t2:#5a8fb0;--t3:#2a5070}
*{box-sizing:border-box;margin:0;padding:0}
body{background:var(--bg);color:var(--t1);font-family:'Rajdhani',sans-serif;min-height:100vh}
body::before{content:'';position:fixed;inset:0;background:radial-gradient(ellipse 80% 40% at 20% 0%,rgba(0,100,200,.08),transparent 60%),radial-gradient(ellipse 60% 30% at 80% 100%,rgba(0,229,255,.05),transparent 60%);pointer-events:none;z-index:0}
.scanlines{position:fixed;inset:0;background:repeating-linear-gradient(0deg,transparent,transparent 2px,rgba(0,0,0,.03) 2px,rgba(0,0,0,.03) 4px);pointer-events:none;z-index:0}
#app{position:relative;z-index:1}
header{background:linear-gradient(135deg,#061525,#0b1e35 50%,#061525);border-bottom:1px solid var(--border);padding:16px 32px;display:flex;justify-content:space-between;align-items:center;position:sticky;top:0;z-index:100}
header h1{font-family:'Orbitron',monospace;font-size:1.4rem;font-weight:900;background:linear-gradient(90deg,var(--cyan),var(--green));-webkit-background-clip:text;-webkit-text-fill-color:transparent;letter-spacing:2px}
header p{color:var(--t2);font-size:.72rem;letter-spacing:3px;text-transform:uppercase;margin-top:2px}
.hdr-right{display:flex;flex-direction:column;gap:4px;align-items:flex-end}
.welcome{color:var(--cyan);font-family:'Orbitron',monospace;font-size:.8rem}
.hclock{color:var(--t2);font-family:'Share Tech Mono',monospace;font-size:.7rem}
.live-pill{display:flex;align-items:center;gap:6px;background:rgba(0,255,157,.07);border:1px solid rgba(0,255,157,.2);padding:3px 10px;border-radius:20px;font-size:.6rem;font-family:'Orbitron',monospace;color:var(--green)}
@keyframes pulse{0%,100%{opacity:1}50%{opacity:.3}}
@keyframes fadein{from{opacity:0;transform:translateY(6px)}to{opacity:1;transform:none}}
@keyframes spin{to{transform:rotate(360deg)}}
.ldot{width:6px;height:6px;background:var(--green);border-radius:50%;animation:pulse 2s infinite;flex-shrink:0}
.sec{padding:18px 32px}
.sec-title{font-family:'Orbitron',monospace;font-size:.68rem;font-weight:700;letter-spacing:4px;text-transform:uppercase;color:var(--cyan);margin-bottom:14px;border-left:3px solid var(--cyan);padding-left:10px;display:flex;align-items:center;gap:10px}
.badge-pill{background:rgba(0,229,255,.1);border:1px solid rgba(0,229,255,.25);color:var(--cyan);padding:2px 10px;border-radius:20px;font-size:.62rem;font-family:'Orbitron',monospace}
.xl-pill{background:rgba(0,255,157,.08);border:1px solid rgba(0,255,157,.2);color:var(--green);padding:2px 8px;border-radius:20px;font-size:.55rem;font-family:'Orbitron',monospace;margin-left:4px}
.filter-bar{display:flex;align-items:center;gap:10px;margin-bottom:14px;flex-wrap:wrap}
.filter-group{display:flex;align-items:center;gap:6px}
.filter-label{color:var(--t2);font-size:.58rem;letter-spacing:2px;text-transform:uppercase;font-family:'Orbitron',monospace}
.filter-select{background:#0a1628;border:1px solid var(--border);color:var(--t1);padding:4px 10px;border-radius:6px;font-family:'Share Tech Mono',monospace;font-size:.7rem;cursor:pointer;outline:none;transition:.2s}
.filter-select:focus,.filter-select:hover{border-color:var(--cyan);color:var(--cyan)}
.filter-select option{background:#0a1628}
.filter-reset{background:none;border:1px solid rgba(255,214,0,.3);color:var(--yellow);padding:4px 10px;border-radius:6px;font-family:'Orbitron',monospace;font-size:.55rem;letter-spacing:1px;cursor:pointer;transition:.2s}
.filter-reset:hover{border-color:var(--yellow);background:rgba(255,214,0,.07)}
.carousel-wrap{display:flex;align-items:center;gap:10px}
.carousel-btn{background:#0a1628;border:1px solid var(--border);color:var(--cyan);width:36px;height:36px;border-radius:50%;font-size:1.1rem;cursor:pointer;display:flex;align-items:center;justify-content:center;transition:.2s;flex-shrink:0}
.carousel-btn:hover{border-color:var(--cyan);background:rgba(0,229,255,.08);box-shadow:0 0 10px rgba(0,229,255,.2)}
.carousel-btn:disabled{opacity:.3;cursor:not-allowed}
.s-grid{display:flex;gap:13px;overflow:hidden;flex:1;min-width:0}
.scard{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:15px;cursor:pointer;transition:all .25s;position:relative;overflow:hidden;animation:fadein .4s ease both;flex:0 0 210px;min-width:210px}
.scard::before{content:'';position:absolute;top:0;left:0;right:0;height:2px;background:linear-gradient(90deg,var(--cyan),transparent);opacity:0;transition:.3s}
.scard:hover,.scard.active{border-color:var(--cyan);box-shadow:0 0 16px rgba(0,229,255,.28);transform:translateY(-2px)}
.scard:hover::before,.scard.active::before{opacity:1}
.carousel-info{color:var(--t2);font-family:'Share Tech Mono',monospace;font-size:.65rem;white-space:nowrap;flex-shrink:0}
.shift-badge{display:inline-block;padding:2px 9px;border-radius:20px;font-size:.57rem;font-weight:700;letter-spacing:2px;text-transform:uppercase;background:rgba(0,229,255,.1);color:var(--cyan);border:1px solid rgba(0,229,255,.22);margin-bottom:8px}
.scard .driver-line{font-size:.88rem;font-weight:700;color:var(--t1);margin-bottom:1px}
.scard .badge-line{color:var(--cyan);font-family:'Share Tech Mono',monospace;font-size:.72rem;margin-bottom:2px}
.sname{color:var(--t3);font-size:.68rem;font-family:'Share Tech Mono',monospace;margin-bottom:2px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.smeta{color:var(--t3);font-size:.65rem;font-family:'Share Tech Mono',monospace;line-height:1.55}
.dfri-row{display:flex;justify-content:space-between;align-items:center;margin-top:9px;padding-top:9px;border-top:1px solid var(--border)}
.dfri-lbl{color:var(--t2);font-size:.62rem}
.dfri-num{font-family:'Orbitron',monospace;font-size:1.1rem;font-weight:700}
.c-low{color:var(--green)}.c-med{color:var(--yellow)}.c-high{color:var(--red)}
.vbtn{display:block;width:100%;margin-top:9px;padding:5px;text-align:center;border:1px solid var(--border);border-radius:6px;font-size:.66rem;color:var(--t2);cursor:pointer;background:none;font-family:'Rajdhani',sans-serif;letter-spacing:1px;transition:.2s}
.vbtn:hover{border-color:var(--cyan);color:var(--cyan)}
.info-bar-wrap{display:flex;align-items:stretch;background:var(--card);border:1px solid var(--border);border-radius:10px;overflow:hidden}
.info-bar{flex:1;padding:13px 20px;display:grid;grid-template-columns:repeat(8,1fr);gap:10px}
.pdf-btn-wrap{display:flex;align-items:center;padding:12px 16px;border-left:1px solid var(--border)}
.pdf-btn{display:flex;align-items:center;gap:8px;background:linear-gradient(135deg,#1a0010,#2d001a);border:1px solid rgba(255,61,107,.6);color:#ff3d6b;padding:10px 18px;border-radius:8px;cursor:pointer;font-family:'Orbitron',monospace;font-size:.6rem;font-weight:700;letter-spacing:1.5px;text-transform:uppercase;transition:all .25s;white-space:nowrap}
.pdf-btn:hover{background:linear-gradient(135deg,#2d001a,#440020);border-color:#ff3d6b;box-shadow:0 0 22px rgba(255,61,107,.5);transform:translateY(-1px)}
.pdf-btn:disabled{opacity:.6;pointer-events:none}
.ii .lbl{color:var(--t2);font-size:.58rem;letter-spacing:2px;text-transform:uppercase}
.ii .val{color:var(--cyan);font-family:'Share Tech Mono',monospace;font-size:.77rem;margin-top:3px;font-weight:700;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.ii .val.name-val{color:var(--t1);font-family:'Rajdhani',sans-serif;font-size:.95rem;font-weight:700}
.kpi-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:13px}
.kcard{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:17px;display:flex;align-items:center;gap:13px;transition:.25s}
.kcard:hover{transform:translateY(-2px)}
.kico{font-size:1.8rem}
.klbl{font-size:.58rem;letter-spacing:2px;text-transform:uppercase;color:var(--t2)}
.kval{font-family:'Orbitron',monospace;font-size:1.85rem;font-weight:900;line-height:1;margin-top:3px}
.kunit{font-size:.7rem;color:var(--t2);margin-left:3px;font-family:'Rajdhani',sans-serif}
.k-cyan .kval{color:var(--cyan)}.k-green .kval{color:var(--green)}.k-yellow .kval{color:var(--yellow)}.k-red .kval{color:var(--red)}
.cg1{display:grid;grid-template-columns:1fr 1fr 1fr 280px;gap:13px}
.cg2{display:grid;grid-template-columns:1fr 1fr 1fr 280px;gap:13px;margin-top:13px}
.cg3{display:grid;grid-template-columns:1fr 1fr;gap:13px;margin-top:13px}
.cc{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:13px}
.ctitle{font-size:.58rem;letter-spacing:2px;text-transform:uppercase;color:var(--t2);margin-bottom:9px}
.cwrap{position:relative;height:138px}
.rcard{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:13px;display:flex;flex-direction:column;align-items:center}
.ring-wrap{position:relative;width:115px;height:115px;margin:5px auto}
.ring-wrap canvas{position:absolute;inset:0}
.ring-center{position:absolute;inset:0;display:flex;flex-direction:column;align-items:center;justify-content:center}
.rscore{font-family:'Orbitron',monospace;font-size:1.7rem;font-weight:900;line-height:1}
.rmax{font-size:.62rem;color:var(--t2)}
.rlabel{font-size:.7rem;font-weight:700;margin-top:2px}
.rlegend{display:flex;gap:8px;margin-top:7px;font-size:.58rem;flex-wrap:wrap;justify-content:center}
.rdot{width:7px;height:7px;border-radius:50%;display:inline-block;margin-right:3px;vertical-align:middle}
.bot-grid{display:grid;grid-template-columns:1fr 1fr 1fr 1fr;gap:13px}
.dcard{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:17px}
.dcard.alert-card{border-color:rgba(255,61,107,.22)}
.dhead{display:flex;align-items:center;gap:7px;font-family:'Orbitron',monospace;font-size:.62rem;letter-spacing:2px;text-transform:uppercase;margin-bottom:13px}
.dhead.cy{color:var(--cyan)}.dhead.ora{color:var(--orange)}.dhead.red{color:var(--red)}.dhead.pur{color:var(--purple)}.dhead.grn{color:var(--green)}
.drow{display:flex;justify-content:space-between;align-items:center;padding:6px 0;border-bottom:1px solid rgba(26,58,92,.5);font-size:.8rem}
.drow:last-child{border-bottom:none}
.dlbl{color:var(--t2)}
.dval{font-family:'Share Tech Mono',monospace;font-weight:700}
.dv-g{color:var(--green)}.dv-y{color:var(--yellow)}.dv-r{color:var(--red)}.dv-c{color:var(--cyan)}
.abadge{padding:2px 7px;border-radius:4px;font-family:'Orbitron',monospace;font-size:.7rem;font-weight:700}
.ab-r{background:rgba(255,61,107,.15);color:var(--red)}.ab-y{background:rgba(255,214,0,.15);color:var(--yellow)}.ab-g{background:rgba(0,255,157,.15);color:var(--green)}
.json-panel{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:17px;margin-top:13px}
.json-tabs{display:flex;gap:7px;margin-bottom:11px;flex-wrap:wrap}
.jtab{padding:4px 13px;border-radius:6px;border:1px solid var(--border);font-size:.66rem;font-family:'Share Tech Mono',monospace;color:var(--t2);cursor:pointer;transition:.2s;background:none}
.jtab:hover,.jtab.active{border-color:var(--cyan);color:var(--cyan);background:rgba(0,229,255,.05)}
.json-body{font-family:'Share Tech Mono',monospace;font-size:.7rem;color:var(--t2);line-height:1.7;max-height:250px;overflow-y:auto;background:rgba(0,0,0,.3);border-radius:6px;padding:11px;white-space:pre-wrap;word-break:break-all}
.json-body::-webkit-scrollbar{width:4px}.json-body::-webkit-scrollbar-thumb{background:var(--border);border-radius:2px}
.jk{color:var(--cyan)}.jvs{color:var(--yellow)}.jv{color:var(--green)}.jvn{color:var(--orange)}
#loading{text-align:center;padding:70px 32px;color:var(--t2)}
#loading h2{font-family:'Orbitron',monospace;font-size:1.05rem;color:var(--t3);margin-bottom:8px}
#nodata{text-align:center;padding:70px 32px;color:var(--t2);display:none}
#nodata h2{font-family:'Orbitron',monospace;font-size:1.05rem;color:var(--t3);margin-bottom:8px}
.spinner{width:34px;height:34px;border:3px solid var(--border);border-top-color:var(--cyan);border-radius:50%;animation:spin 1s linear infinite;margin:0 auto 15px}
.toast{position:fixed;bottom:24px;right:24px;background:#0f1e36;border:1px solid var(--cyan);color:var(--cyan);padding:10px 20px;border-radius:8px;font-family:'Orbitron',monospace;font-size:.7rem;letter-spacing:1px;z-index:9999;opacity:0;transform:translateY(10px);transition:all .3s}
.toast.show{opacity:1;transform:translateY(0)}
</style>
</head>
<body>
<div class="scanlines"></div>
<div id="app">
<header>
  <div>
    <h1>Eye Fatigue Detection Dashboard</h1>
    <p>Real-time Analytics &amp; Monitoring System</p>
  </div>
  <div class="hdr-right">
    <div class="welcome">Welcome, Admin</div>
    <div class="hclock" id="clock">–</div>
    <div class="live-pill"><div class="ldot"></div><span id="liveStatus">Connecting…</span></div>
  </div>
</header>

<div class="sec" id="secSessions" style="display:none">
  <div class="sec-title">Select Session to Analyze <span class="badge-pill" id="scount">0 Sessions</span></div>
  <div class="filter-bar">
    <div class="filter-group">
      <span class="filter-label">Month</span>
      <select class="filter-select" id="fMonth" onchange="applyFilters()">
        <option value="">All</option>
      </select>
    </div>
    <div class="filter-group">
      <span class="filter-label">Week</span>
      <select class="filter-select" id="fWeek" onchange="applyFilters()">
        <option value="">All</option>
      </select>
    </div>
    <div class="filter-group">
      <span class="filter-label">Day</span>
      <select class="filter-select" id="fDay" onchange="applyFilters()">
        <option value="">All</option>
      </select>
    </div>
    <button class="filter-reset" onclick="resetFilters()">&#10005; Reset</button>
    <span class="carousel-info" id="filterInfo"></span>
  </div>
  <div class="carousel-wrap">
    <button class="carousel-btn" id="btnPrev" onclick="carouselPrev()">&#8249;</button>
    <div class="s-grid" id="scards"></div>
    <button class="carousel-btn" id="btnNext" onclick="carouselNext()">&#8250;</button>
  </div>
  <div style="text-align:center;margin-top:8px">
    <span class="carousel-info" id="carouselInfo"></span>
  </div>
</div>

<div id="loading"><div class="spinner"></div><h2>Scanning Sessions…</h2><p>Reading fatigue_detection_data/</p></div>
<div id="nodata"><h2>No Sessions Found</h2><p>Waiting for data — will update automatically.</p></div>

<div id="analytics" style="display:none">
  <div class="sec">
    <div class="sec-title">Session Information</div>
    <div class="info-bar-wrap">
      <div class="info-bar">
        <div class="ii"><div class="lbl">Driver Name</div><div class="val name-val" id="iDriver">–</div></div>
        <div class="ii"><div class="lbl">Badge ID</div><div class="val" id="iBadge">–</div></div>
        <div class="ii"><div class="lbl">Shift</div><div class="val" id="iShift">–</div></div>
        <div class="ii"><div class="lbl">Session ID</div><div class="val" id="iId">–</div></div>
        <div class="ii"><div class="lbl">Session Start</div><div class="val" id="iStart">–</div></div>
        <div class="ii"><div class="lbl">Session End</div><div class="val" id="iEnd">–</div></div>
        <div class="ii"><div class="lbl">Duration</div><div class="val" id="iDuration">–</div></div>
        <div class="ii"><div class="lbl">Data Source</div><div class="val" id="iSource">–</div></div>
      </div>
      <div class="pdf-btn-wrap">
        <button class="pdf-btn" id="pdfBtn" onclick="downloadPDF()">
          <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round">
            <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>
            <polyline points="14,2 14,8 20,8"/>
            <line x1="12" y1="18" x2="12" y2="12"/>
            <polyline points="9,15 12,18 15,15"/>
          </svg>
          Download PDF Report
        </button>
      </div>
    </div>
  </div>

  <div class="sec" style="padding-top:0">
    <div class="kpi-grid">
      <div class="kcard k-cyan"><div class="kico">📊</div><div><div class="klbl">Peak DFRI Score</div><div class="kval" id="kDfri">–<span class="kunit">/ 100</span></div></div></div>
      <div class="kcard k-green"><div class="kico">👁️</div><div><div class="klbl">Total Blinks</div><div class="kval" id="kBlinks">–<span class="kunit">blinks</span></div></div></div>
      <div class="kcard k-yellow"><div class="kico">😮</div><div><div class="klbl">Total Yawns</div><div class="kval" id="kYawns">–<span class="kunit">yawns</span></div></div></div>
      <div class="kcard k-red"><div class="kico">😴</div><div><div class="klbl">Micro-Sleeps</div><div class="kval" id="kMicro">–<span class="kunit">episodes</span></div></div></div>
    </div>
  </div>
  <div class="sec" style="padding-top:0">
    <div class="cg1">
      <div class="cc"><div class="ctitle">DFRI Score Over Time</div><div class="cwrap"><canvas id="cDfri"></canvas></div></div>
      <div class="cc"><div class="ctitle">Blink Rate Over Time</div><div class="cwrap"><canvas id="cBlink"></canvas></div></div>
      <div class="cc"><div class="ctitle">Events Summary</div><div class="cwrap"><canvas id="cEvents"></canvas></div></div>
      <div class="rcard">
        <div class="ctitle" style="align-self:flex-start"><span class="ldot" style="display:inline-block;margin-right:5px"></span>Fatigue Status Ring</div>
        <div class="ring-wrap"><canvas id="cRing"></canvas>
          <div class="ring-center"><div class="rscore" id="rScore">–</div><div class="rmax">/ 100</div><div class="rlabel" id="rLabel">–</div></div>
        </div>
        <div class="rlegend">
          <div><span class="rdot" style="background:var(--green)"></span><span style="color:var(--t2)">Low (0-60)</span></div>
          <div><span class="rdot" style="background:var(--yellow)"></span><span style="color:var(--t2)">Med (60-80)</span></div>
          <div><span class="rdot" style="background:var(--red)"></span><span style="color:var(--t2)">High (80+)</span></div>
        </div>
      </div>
    </div>
    <div class="cg2">
      <div class="cc"><div class="ctitle">EAR (Eye Aspect Ratio)</div><div class="cwrap"><canvas id="cEar"></canvas></div></div>
      <div class="cc"><div class="ctitle">PERCLOS Over Time</div><div class="cwrap"><canvas id="cPerclos"></canvas></div></div>
      <div class="cc"><div class="ctitle">Alert Level Distribution</div><div class="cwrap"><canvas id="cAlerts"></canvas></div></div>
      <div class="cc"><div class="ctitle">DFRI Risk Distribution</div><div class="cwrap"><canvas id="cDfriDist"></canvas></div></div>
    </div>
    <div class="cg3">
      <div class="cc"><div class="ctitle">Head Pitch Over Time</div><div class="cwrap"><canvas id="cHead"></canvas></div></div>
      <div class="cc"><div class="ctitle">Fatigue State Distribution</div><div class="cwrap"><canvas id="cFatigueState"></canvas></div></div>
    </div>
  </div>
  <div class="sec" style="padding-top:0">
    <div class="bot-grid">
      <div class="dcard"><div class="dhead cy">📊 DFRI Details</div>
        <div class="drow"><span class="dlbl">Peak DFRI Score</span><span class="dval dv-c" id="dPeak">–</span></div>
        <div class="drow"><span class="dlbl">Average DFRI Score</span><span class="dval dv-c" id="dAvg">–</span></div>
        <div class="drow"><span class="dlbl">Risk Level</span><span class="dval" id="dRisk">–</span></div>
        <div class="drow"><span class="dlbl">Data Points</span><span class="dval dv-c" id="dRows">–</span></div>
      </div>
      <div class="dcard"><div class="dhead ora">👁️ Blink &amp; Eye</div>
        <div class="drow"><span class="dlbl">Total Blinks</span><span class="dval dv-c" id="dBlinks">–</span></div>
        <div class="drow"><span class="dlbl">Avg EAR</span><span class="dval dv-c" id="dEar">–</span></div>
        <div class="drow"><span class="dlbl">Avg Blink Rate</span><span class="dval dv-c" id="dBR">–</span></div>
        <div class="drow"><span class="dlbl">Avg PERCLOS</span><span class="dval dv-c" id="dPerclos">–</span></div>
        <div class="drow"><span class="dlbl">Avg MAR</span><span class="dval dv-c" id="dMar">–</span></div>
      </div>
      <div class="dcard alert-card"><div class="dhead red">⚠️ Alert Summary</div>
        <div class="drow"><span class="dlbl">Total Alerts</span><span class="dval"><span class="abadge ab-r" id="dTotalA">–</span></span></div>
        <div class="drow"><span class="dlbl">High Alerts</span><span class="dval"><span class="abadge ab-r" id="dHighA">–</span></span></div>
        <div class="drow"><span class="dlbl">Medium Alerts</span><span class="dval"><span class="abadge ab-y" id="dMedA">–</span></span></div>
        <div class="drow"><span class="dlbl">Low Alerts</span><span class="dval"><span class="abadge ab-g" id="dLowA">–</span></span></div>
      </div>
      <div class="dcard"><div class="dhead grn">🚦 Break Urgency</div>
        <div class="drow"><span class="dlbl">No Break Needed</span><span class="dval dv-g" id="dBrkNone">–</span></div>
        <div class="drow"><span class="dlbl">Moderate Urgency</span><span class="dval dv-y" id="dBrkMod">–</span></div>
        <div class="drow"><span class="dlbl">High Urgency</span><span class="dval dv-r" id="dBrkHigh">–</span></div>
        <div class="drow"><span class="dlbl">Total Yawns</span><span class="dval dv-c" id="dYawns">–</span></div>
        <div class="drow"><span class="dlbl">Micro-Sleeps</span><span class="dval dv-r" id="dMicro">–</span></div>
      </div>
    </div>
  </div>
  <div class="sec" style="padding-top:0" id="jsonSection">
    <div class="json-panel" id="jsonPanelWrap" style="display:none">
      <div class="dhead pur">🗂️ JSON File Data</div>
      <div class="json-tabs" id="jsonTabs"></div>
      <div class="json-body" id="jsonBody"></div>
    </div>
  </div>
</div>
</div>
<div class="toast" id="toast"></div>

<script>
let SESSIONS=[], activeIdx=0, currentSession=null;
let filteredSessions=[], carouselOffset=0;
const CARDS_VISIBLE=6;
const CHARTS={};

setInterval(()=>{document.getElementById('clock').textContent=new Date().toLocaleString();},1000);

function showToast(msg, dur=3000){
  const t=document.getElementById('toast');
  t.textContent=msg; t.classList.add('show');
  setTimeout(()=>t.classList.remove('show'), dur);
}

async function fetchSessions(){
  try{
    const data=await(await fetch('/api/sessions')).json();
    const prevKey=SESSIONS.map(s=>s.session_id+s.total_rows).join(',');
    const newKey =data.map(s=>s.session_id+s.total_rows).join(',');
    if(newKey!==prevKey){ SESSIONS=data; populateFilters(); renderAll(); }
    document.getElementById('liveStatus').textContent='Live · '+data.length+' session(s)';
  }catch(e){ document.getElementById('liveStatus').textContent='Reconnecting…'; }
}
fetchSessions(); setInterval(fetchSessions,5000);

function parseSessionDate(s){
  const d=s.start_dt||s.session_id||'';
  const m=d.match(/(\d{4})-(\d{2})-(\d{2})/);
  if(m) return new Date(+m[1],+m[2]-1,+m[3]);
  return null;
}

function getWeekNumber(date){
  const d=new Date(Date.UTC(date.getFullYear(),date.getMonth(),date.getDate()));
  const day=d.getUTCDay()||7;
  d.setUTCDate(d.getUTCDate()+4-day);
  const yearStart=new Date(Date.UTC(d.getUTCFullYear(),0,1));
  return Math.ceil((((d-yearStart)/86400000)+1)/7);
}

function populateFilters(){
  const months=new Set(), weeks=new Set(), days=new Set();
  SESSIONS.forEach(s=>{
    const d=parseSessionDate(s);
    if(!d) return;
    months.add(`${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}`);
    weeks.add(`${d.getFullYear()}-W${String(getWeekNumber(d)).padStart(2,'0')}`);
    days.add(`${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`);
  });
  const fillSelect=(id,vals,fmt)=>{
    const el=document.getElementById(id);
    const cur=el.value;
    el.innerHTML='<option value="">All</option>';
    [...vals].sort().forEach(v=>{ const o=document.createElement('option'); o.value=v; o.textContent=fmt?fmt(v):v; if(v===cur)o.selected=true; el.appendChild(o); });
  };
  const monthFmt=v=>{const[y,m]=v.split('-');return new Date(+y,+m-1,1).toLocaleString('default',{month:'long',year:'numeric'});};
  fillSelect('fMonth',months,monthFmt);
  fillSelect('fWeek',weeks);
  fillSelect('fDay',days);
}

function applyFilters(){
  const fm=document.getElementById('fMonth').value;
  const fw=document.getElementById('fWeek').value;
  const fd=document.getElementById('fDay').value;
  filteredSessions=SESSIONS.filter(s=>{
    const d=parseSessionDate(s);
    if(!d) return !fm&&!fw&&!fd;
    if(fm){
      const mv=`${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}`;
      if(mv!==fm) return false;
    }
    if(fw){
      const wv=`${d.getFullYear()}-W${String(getWeekNumber(d)).padStart(2,'0')}`;
      if(wv!==fw) return false;
    }
    if(fd){
      const dv=`${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`;
      if(dv!==fd) return false;
    }
    return true;
  });
  carouselOffset=0;
  const info=document.getElementById('filterInfo');
  const active=(fm||fw||fd);
  info.textContent=active?`${filteredSessions.length} of ${SESSIONS.length} sessions`:'';
  renderCards();
  if(filteredSessions.length>0) loadSessionByGlobal(filteredSessions[0]);
}

function resetFilters(){
  document.getElementById('fMonth').value='';
  document.getElementById('fWeek').value='';
  document.getElementById('fDay').value='';
  applyFilters();
}

function renderAll(){
  document.getElementById('loading').style.display='none';
  if(!SESSIONS.length){
    document.getElementById('nodata').style.display='';
    document.getElementById('secSessions').style.display='none';
    document.getElementById('analytics').style.display='none'; return;
  }
  document.getElementById('nodata').style.display='none';
  document.getElementById('secSessions').style.display='';
  filteredSessions=SESSIONS.slice();
  renderCards();
  const initS=filteredSessions.find(s=>s.session_id===(currentSession&&currentSession.session_id))||filteredSessions[0];
  if(initS) loadSessionByGlobal(initS);
}

function dc(v){return v>=80?'c-high':v>=60?'c-med':'c-low';}

function renderCards(){
  document.getElementById('scount').textContent=SESSIONS.length+' Session(s) Available';
  const g=document.getElementById('scards'); g.innerHTML='';
  const total=filteredSessions.length;
  const end=Math.min(carouselOffset+CARDS_VISIBLE,total);
  const visible=filteredSessions.slice(carouselOffset,end);
  visible.forEach((s,vi)=>{
    const globalI=SESSIONS.indexOf(s);
    const el=document.createElement('div');
    const isActive=currentSession&&currentSession.session_id===s.session_id;
    el.className='scard'+(isActive?' active':'');
    el.style.animationDelay=(vi*.05)+'s';
    const xlBadge=s.has_xlsx?'<span class="xl-pill">XLSX</span>':'';
    el.innerHTML=`<div class="shift-badge">${s.shift}</div>${xlBadge}
      <div class="driver-line">${s.driver_name}</div>
      <div class="badge-line">${s.badge_id}</div>
      <div class="sname" title="${s.session_id}">${s.session_id}</div>
      <div class="smeta">${s.start_dt}<br>${s.duration} · ${s.total_rows} rows</div>
      <div class="dfri-row"><span class="dfri-lbl">Peak DFRI</span>
        <span class="dfri-num ${dc(s.peak_dfri)}">${s.peak_dfri}</span></div>
      <button class="vbtn" onclick="event.stopPropagation();loadSession(${globalI})">View Analytics →</button>`;
    el.onclick=()=>loadSession(globalI); g.appendChild(el);
  });
  // update arrow buttons
  document.getElementById('btnPrev').disabled=carouselOffset<=0;
  document.getElementById('btnNext').disabled=carouselOffset+CARDS_VISIBLE>=total;
  // update counter
  const ci=document.getElementById('carouselInfo');
  if(total>CARDS_VISIBLE){
    ci.textContent=`Showing ${carouselOffset+1}–${end} of ${total}`;
  } else {
    ci.textContent=total>0?`${total} session${total!==1?'s':''}`:'' ;
  }
}

function carouselPrev(){
  if(carouselOffset>0){ carouselOffset=Math.max(0,carouselOffset-CARDS_VISIBLE); renderCards(); }
}

function carouselNext(){
  if(carouselOffset+CARDS_VISIBLE<filteredSessions.length){ carouselOffset+=CARDS_VISIBLE; renderCards(); }
}

function loadSessionByGlobal(s){ loadSession(SESSIONS.indexOf(s)); }

function loadSession(idx){
  activeIdx=idx; currentSession=SESSIONS[idx];
  renderCards();
  const s=currentSession;
  document.getElementById('iDriver').textContent=s.driver_name||'–';
  document.getElementById('iBadge').textContent =s.badge_id||'–';
  document.getElementById('iShift').textContent =s.shift;
  document.getElementById('iId').textContent    =s.session_id;
  document.getElementById('iStart').textContent =s.start_dt;
  document.getElementById('iEnd').textContent   =s.end_dt;
  document.getElementById('iDuration').textContent=s.duration||'–';
  document.getElementById('iSource').textContent=s.has_xlsx?'CSV + XLSX':'CSV only';
  document.getElementById('kDfri').innerHTML   =s.peak_dfri+`<span class="kunit">/ 100</span>`;
  document.getElementById('kBlinks').innerHTML =s.total_blinks+`<span class="kunit">blinks</span>`;
  document.getElementById('kYawns').innerHTML  =s.total_yawns+`<span class="kunit">yawns</span>`;
  document.getElementById('kMicro').innerHTML  =s.total_micro+`<span class="kunit">episodes</span>`;
  document.getElementById('rScore').textContent=s.peak_dfri;
  const rl=document.getElementById('rLabel');
  if(s.peak_dfri>=80){rl.textContent='High Fatigue';rl.style.color='var(--red)';}
  else if(s.peak_dfri>=60){rl.textContent='Moderate Fatigue';rl.style.color='var(--yellow)';}
  else{rl.textContent='Low Fatigue';rl.style.color='var(--green)';}
  document.getElementById('dPeak').textContent   =s.peak_dfri+'/100';
  document.getElementById('dAvg').textContent    =s.avg_dfri+'/100';
  const rEl=document.getElementById('dRisk');
  if(s.peak_dfri>=80){rEl.textContent='HIGH';rEl.className='dval dv-r';}
  else if(s.peak_dfri>=60){rEl.textContent='MEDIUM';rEl.className='dval dv-y';}
  else{rEl.textContent='LOW';rEl.className='dval dv-g';}
  document.getElementById('dRows').textContent   =s.total_rows.toLocaleString();
  document.getElementById('dBlinks').textContent =s.total_blinks;
  document.getElementById('dEar').textContent    =s.avg_ear;
  document.getElementById('dBR').textContent     =s.avg_blink_rate;
  document.getElementById('dPerclos').textContent=s.avg_perclos;
  document.getElementById('dMar').textContent    =s.avg_mar;
  const ta=s.alert_low+s.alert_med+s.alert_high;
  document.getElementById('dTotalA').textContent =ta;
  document.getElementById('dHighA').textContent  =s.alert_high;
  document.getElementById('dMedA').textContent   =s.alert_med;
  document.getElementById('dLowA').textContent   =s.alert_low;
  document.getElementById('dBrkNone').textContent=s.break_none||0;
  document.getElementById('dBrkMod').textContent =s.break_mod||0;
  document.getElementById('dBrkHigh').textContent=s.break_high||0;
  document.getElementById('dYawns').textContent  =s.total_yawns;
  document.getElementById('dMicro').textContent  =s.total_micro;
  renderJsonPanel(s); renderCharts(s);
  document.getElementById('analytics').style.display='';
}

function syntaxHL(obj){
  return JSON.stringify(obj,null,2).replace(/("(\\u[a-zA-Z0-9]{4}|\\[^u]|[^\\"])*"(\s*:)?|\b(true|false|null)\b|-?\d+(?:\.\d*)?(?:[eE][+\-]?\d+)?)/g,m=>{
    if(/^"/.test(m)) return /:$/.test(m)?`<span class="jk">${m}</span>`:`<span class="jvs">${m}</span>`;
    if(/true|false|null/.test(m)) return `<span class="jv">${m}</span>`;
    return `<span class="jvn">${m}</span>`;
  });
}
function renderJsonPanel(s){
  const wrap=document.getElementById('jsonPanelWrap');
  const tabs=document.getElementById('jsonTabs');
  const body=document.getElementById('jsonBody');
  const keys=Object.keys(s.json_data||{});
  if(!keys.length){wrap.style.display='none';return;}
  wrap.style.display=''; tabs.innerHTML='';
  keys.forEach((k,i)=>{
    const btn=document.createElement('button');
    btn.className='jtab'+(i===0?' active':''); btn.textContent=k+'.json';
    btn.onclick=()=>{document.querySelectorAll('.jtab').forEach(b=>b.classList.remove('active'));
      btn.classList.add('active'); body.innerHTML=syntaxHL(s.json_data[k]);};
    tabs.appendChild(btn);
  });
  body.innerHTML=syntaxHL(s.json_data[keys[0]]);
}

function kill(id){if(CHARTS[id]){CHARTS[id].destroy();delete CHARTS[id];}}
const BASE={responsive:true,maintainAspectRatio:false,plugins:{legend:{display:false}},
  scales:{x:{ticks:{color:'#2a5070',font:{size:8},maxTicksLimit:7},grid:{color:'rgba(26,58,92,.3)'}},
          y:{ticks:{color:'#2a5070',font:{size:8}},grid:{color:'rgba(26,58,92,.3)'}}},
  elements:{point:{radius:0}},animation:{duration:400}};
function lineChart(id,labels,values,color){
  kill(id);
  const ctx=document.getElementById(id).getContext('2d');
  const g=ctx.createLinearGradient(0,0,0,138);
  const c=color.replace('rgb(','').replace(')','').split(',');
  g.addColorStop(0,`rgba(${c},0.15)`);g.addColorStop(1,`rgba(${c},0)`);
  CHARTS[id]=new Chart(ctx,{type:'line',data:{labels,datasets:[{data:values,borderColor:color,backgroundColor:g,fill:true,tension:.35,borderWidth:1.5}]},options:BASE});
}
function barChart(id,labels,values,colors){
  kill(id);
  CHARTS[id]=new Chart(document.getElementById(id),{type:'bar',
    data:{labels,datasets:[{data:values,backgroundColor:colors,borderRadius:4}]},
    options:{...BASE,scales:{x:{ticks:{color:'#2a5070',font:{size:9}},grid:{display:false}},y:{ticks:{color:'#2a5070',font:{size:8}},grid:{color:'rgba(26,58,92,.3)'}}}}});
}
function ringChart(id,score){
  kill(id); const col=score>=80?'#ff3d6b':score>=60?'#ffd600':'#00ff9d';
  CHARTS[id]=new Chart(document.getElementById(id),{type:'doughnut',
    data:{datasets:[{data:[score,100-score],backgroundColor:[col,'rgba(26,58,92,.4)'],borderWidth:0,circumference:270,rotation:225}]},
    options:{responsive:true,maintainAspectRatio:false,cutout:'80%',plugins:{legend:{display:false},tooltip:{enabled:false}},animation:{duration:600}}});
}
function renderCharts(s){
  const L=s.chart.labels;
  lineChart('cDfri',L,s.chart.dfri,'rgb(0,229,255)');
  lineChart('cBlink',L,s.chart.blink_rate,'rgb(0,255,157)');
  lineChart('cEar',L,s.chart.ear,'rgb(255,140,66)');
  lineChart('cPerclos',L,s.chart.perclos,'rgb(191,127,255)');
  lineChart('cHead',L,s.chart.head_pitch,'rgb(255,214,0)');
  barChart('cEvents',['Blinks','Yawns','Micro-Sleeps'],[s.total_blinks,s.total_yawns,s.total_micro],['#4a9eff','#ffd600','#ff3d6b']);
  barChart('cAlerts',['No Alert','Low','Med','High'],[s.alert_none,s.alert_low,s.alert_med,s.alert_high],['#00ff9d','#4a9eff','#ffd600','#ff3d6b']);
  barChart('cDfriDist',['Low','Med','High'],[s.dfri_low,s.dfri_med,s.dfri_high],['#00ff9d','#ffd600','#ff3d6b']);
  barChart('cFatigueState',['Normal','Moderate','Severe'],[s.fl_normal,s.fl_moderate,s.fl_severe],['#00ff9d','#ffd600','#ff3d6b']);
  ringChart('cRing',s.peak_dfri);
}

async function downloadPDF(){
  if(!currentSession){ showToast('No session loaded'); return; }
  const btn=document.getElementById('pdfBtn');
  btn.disabled=true;
  btn.innerHTML=`<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5"><circle cx="12" cy="12" r="10"/><path d="M12 6v6l4 2"/></svg> Generating…`;
  showToast('Building PDF report…', 8000);
  try{
    const resp=await fetch('/generate-pdf?session='+encodeURIComponent(currentSession.session_id));
    if(!resp.ok) throw new Error(await resp.text());
    const blob=await resp.blob();
    const url=URL.createObjectURL(blob);
    const a=document.createElement('a');
    a.href=url; a.download=currentSession.session_id+'_report.pdf';
    document.body.appendChild(a); a.click();
    document.body.removeChild(a); URL.revokeObjectURL(url);
    showToast('✓ PDF downloaded successfully');
  }catch(e){
    showToast('Error: '+e.message);
  }
  btn.disabled=false;
  btn.innerHTML=`<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14,2 14,8 20,8"/><line x1="12" y1="18" x2="12" y2="12"/><polyline points="9,15 12,18 15,15"/></svg> Download PDF Report`;
}
</script>
</body>
</html>"""

class Handler(http.server.BaseHTTPRequestHandler):
    def do_GET(self):
        path = self.path.split('?')[0]
        qs   = urllib.parse.parse_qs(self.path[self.path.find('?')+1:]) if '?' in self.path else {}

        if path == '/api/sessions':
            with _lock:
                payload = json.dumps(_sessions, default=str).encode('utf-8')
            self.send_response(200)
            self.send_header('Content-Type', 'application/json')
            self.end_headers()
            self.wfile.write(payload)

        elif path == '/generate-pdf':
            sid = qs.get('session', [None])[0]
            with _lock:
                session = next((s for s in _sessions if s['session_id']==sid), None)
            if not session:
                self.send_response(404)
                self.end_headers()
                self.wfile.write(b'Session not found')
                return
            try:
                pdf_bytes = build_pdf(session)
                fname = f"{sid}_report.pdf"
                self.send_response(200)
                self.send_header('Content-Type', 'application/pdf')
                self.send_header('Content-Disposition', f'attachment; filename="{fname}"')
                self.send_header('Content-Length', str(len(pdf_bytes)))
                self.end_headers()
                self.wfile.write(pdf_bytes)
                print(f"  📄 PDF generated for {sid} ({len(pdf_bytes)//1024} KB)")
            except Exception as e:
                import traceback
                err = traceback.format_exc()
                print(f"  [ERROR] PDF generation: {e}\n{err}")
                self.send_response(500)
                self.end_headers()
                self.wfile.write(str(e).encode())

        else:
            self.send_response(200)
            self.send_header('Content-Type', 'text/html; charset=utf-8')
            self.end_headers()
            self.wfile.write(DASHBOARD_HTML.encode('utf-8'))

    def log_message(self, fmt, *args): pass

def main():
    global _sessions, _last_hash
    print("\n╔══════════════════════════════════════════════════════╗")
    print("║   Eye Fatigue Detection — Live Dashboard + PDF      ║")
    print("╚══════════════════════════════════════════════════════╝\n")
    print(f"📂  Watching : {BASE_DIR}")
    print(f"📄  PDF      : generated server-side (ReportLab + matplotlib)")
    print(f"🔄  Refresh  : every {POLL_SECS}s\n")

    if not BASE_DIR.exists():
        print("⚠️  Folder not found yet — will pick up data as it appears.\n")

    initial = scan_all()
    with _lock:
        _sessions  = initial
        _last_hash = hashlib.md5(
            json.dumps([s['session_id']+str(s['total_rows']) for s in initial]).encode()
        ).hexdigest()
    print(f"\n✅  {len(initial)} session(s) ready.\n")

    threading.Thread(target=watcher_loop, daemon=True).start()
    server = http.server.HTTPServer(("localhost", PORT), Handler)
    threading.Thread(target=server.serve_forever, daemon=True).start()

    url = f"http://localhost:{PORT}"
    print(f"🌐  Dashboard → {url}")
    print("    Opening browser now…")
    print("    Keep this terminal open. Ctrl+C to stop.\n")
    webbrowser.open(url)

    try:
        while True: time.sleep(1)
    except KeyboardInterrupt:
        print("\n👋  Stopped.")

if __name__ == "__main__":
    main()