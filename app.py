import os, re, json, time, shutil, hashlib, sqlite3, zipfile, tempfile
from pathlib import Path
from datetime import datetime, date, timedelta

import pandas as pd
import streamlit as st
from dotenv import load_dotenv
from google import genai
from google.genai import types

APP_DIR = Path(__file__).resolve().parent
load_dotenv(APP_DIR / '.env')
DB_PATH = APP_DIR / 'shift_activity.db'
PHOTO_DIR = APP_DIR / 'photos'
BACKUP_DIR = APP_DIR / 'backups'
LEGACY_XLSX = APP_DIR / 'Shift_Activity_Automation_Starter.xlsx'
EXPORT_NAME = 'Shift_Activity_Report.xlsx'          # name of the file you download from the browser
MASTER_XLSX = APP_DIR / 'Shift_Activity_Master.xlsx'  # always-up-to-date Excel file kept in the project folder
NEW_ST = tuple(int(x) for x in re.findall(r'\d+', st.__version__)[:2]) >= (1, 50)
def _w():
    """Full-width setting that works on both old and new Streamlit versions."""
    return {'width': 'stretch'} if NEW_ST else {'use_container_width': True}


ACTIVITY_FIELDS = [
    'date','section','shift_incharge','shift','serial_no','work_order_or_informed_by','crew',
    'time_started','equipment_name_or_code','job_allotted_or_defects_observed',
    'actual_work_performed','spares_consumed','time_completed','total_time_taken',
    'verification_needed','source_image','notes'
]
PENDING_FIELDS = ['date','section','shift','serial_no','pending_job_details','status','utd','source_image','verification_needed']
ACTIVITY_LABELS = {
    'activity_id':'Activity ID','date':'Date','section':'Section','shift_incharge':'Shift Incharge','shift':'Shift',
    'serial_no':'S.No.','work_order_or_informed_by':'Work Order No. / Informed By','crew':'Crew',
    'time_started':'Time Started','equipment_name_or_code':'Equipment Name / Code',
    'job_allotted_or_defects_observed':'Job Allotted / Defects Observed','actual_work_performed':'Actual Work Performed',
    'spares_consumed':'Spares Consumed','time_completed':'Time Completed','total_time_taken':'Total Time Taken',
    'verification_needed':'Verification Needed','source_image':'Source Image','notes':'Notes'
}
PENDING_LABELS = {'pending_id':'Pending ID','date':'Date','section':'Section','shift':'Shift','serial_no':'S.No.',
    'pending_job_details':'Pending Job Details','status':'Status','utd':'UTD','source_image':'Source Image',
    'verification_needed':'Verification Needed'}

st.set_page_config(page_title='Shift Activity Automation', page_icon='📋', layout='wide')
st.markdown('''<style>
:root{--navy:#142536;--orange:#f28c28}.stApp{background:#f3f6f8;color:#182635}
.block-container{max-width:1550px;padding-top:1.4rem;padding-bottom:3rem}
.sa-hero{background:linear-gradient(115deg,#142536,#294a62);padding:25px 30px;border-radius:15px;color:white;margin-bottom:20px;border-bottom:5px solid #f28c28}
.sa-kicker{color:#ffb15e;font-size:12px;font-weight:800;letter-spacing:2px}.sa-title{color:white;font-size:30px;font-weight:850;margin:5px 0}.sa-sub{color:#d2dde6;margin:0}
div[data-testid="stMetric"]{background:white;border:1px solid #dce4ea;border-left:4px solid #f28c28;padding:13px 15px;border-radius:10px}
div.stButton>button[kind="primary"]{background:#e77d1b;border-color:#e77d1b;color:white;font-weight:700}
</style>
<div class="sa-hero"><div class="sa-kicker">PLANT OPERATIONS • MAINTENANCE REPORTING</div><div class="sa-title">SHIFT ACTIVITY AUTOMATION</div><p class="sa-sub">Photo reading • Shift dashboard • Excel records • Secure local backup</p></div>''', unsafe_allow_html=True)


def connect():
    con = sqlite3.connect(DB_PATH, timeout=30)
    con.row_factory = sqlite3.Row
    con.execute('PRAGMA foreign_keys=ON')
    return con

def txt(v):
    if v is None or (isinstance(v, float) and pd.isna(v)): return ''
    return str(v).strip()

def norm_date(v):
    if not txt(v): return ''
    if re.fullmatch(r'\d{4}-\d{2}-\d{2}', txt(v)[:10]) and len(txt(v)) in (10, 19): return txt(v)[:10]
    try: return pd.to_datetime(v, dayfirst=True, errors='raise').date().isoformat()
    except Exception: return txt(v)

def init_db():
    PHOTO_DIR.mkdir(exist_ok=True); BACKUP_DIR.mkdir(exist_ok=True)
    with connect() as con:
        con.executescript('''
        CREATE TABLE IF NOT EXISTS uploads(
          id INTEGER PRIMARY KEY AUTOINCREMENT, sha256 TEXT NOT NULL UNIQUE, original_name TEXT NOT NULL,
          stored_path TEXT NOT NULL, uploaded_at TEXT NOT NULL, extracted_at TEXT, saved_at TEXT,
          ai_status TEXT NOT NULL DEFAULT 'Uploaded');
        CREATE TABLE IF NOT EXISTS activities(
          activity_id INTEGER PRIMARY KEY, date TEXT, section TEXT, shift_incharge TEXT, shift TEXT, serial_no INTEGER,
          work_order_or_informed_by TEXT, crew TEXT, time_started TEXT, equipment_name_or_code TEXT,
          job_allotted_or_defects_observed TEXT, actual_work_performed TEXT, spares_consumed TEXT,
          time_completed TEXT, total_time_taken TEXT, verification_needed TEXT, source_image TEXT, notes TEXT,
          upload_id INTEGER, created_at TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS pending_jobs(
          pending_id INTEGER PRIMARY KEY, date TEXT, section TEXT, shift TEXT, serial_no INTEGER,
          pending_job_details TEXT, status TEXT, utd TEXT, source_image TEXT, verification_needed TEXT,
          upload_id INTEGER, created_at TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS backup_log(
          id INTEGER PRIMARY KEY AUTOINCREMENT, backup_at TEXT NOT NULL, backup_file TEXT NOT NULL,
          status TEXT NOT NULL, details TEXT DEFAULT '');
        CREATE TABLE IF NOT EXISTS settings(setting_key TEXT PRIMARY KEY, setting_value TEXT NOT NULL);
        ''')
        # Keep older databases compatible without requiring operator/person profiles.
        for table, additions in {
            'uploads': [('sha256','TEXT'),('original_name','TEXT'),('stored_path','TEXT'),('uploaded_at','TEXT'),('extracted_at','TEXT'),('saved_at','TEXT'),('ai_status',"TEXT DEFAULT 'Uploaded'"),('draft_json','TEXT')],
            'activities': [(c,'TEXT') for c in ACTIVITY_FIELDS if c not in ['date','serial_no','verification_needed','source_image']],
            'pending_jobs': [(c,'TEXT') for c in PENDING_FIELDS if c not in ['date','serial_no','verification_needed','source_image']]
        }.items():
            cols = {r[1] for r in con.execute(f'PRAGMA table_info({table})').fetchall()}
            for col, typ in additions:
                if col not in cols:
                    try: con.execute(f'ALTER TABLE {table} ADD COLUMN {col} {typ}')
                    except sqlite3.OperationalError: pass

def import_legacy_excel_once():
    if not LEGACY_XLSX.exists(): return 'No starter Excel workbook found; a new local database will be used.'
    with connect() as con:
        if con.execute("SELECT 1 FROM settings WHERE setting_key='legacy_import_complete'").fetchone():
            return 'Existing Excel workbook was already imported earlier.'
        try:
            adf = pd.read_excel(LEGACY_XLSX, sheet_name='Activities').fillna('')
            pdf = pd.read_excel(LEGACY_XLSX, sheet_name='Pending Jobs').fillna('')
        except Exception as e: return f'Excel import was not completed: {e}'
        now = datetime.now().isoformat(timespec='seconds')
        for _, r in adf.iterrows():
            aid = pd.to_numeric(r.get('Activity ID'), errors='coerce')
            if pd.isna(aid): continue
            vals = (int(aid), norm_date(r.get('Date')),txt(r.get('Section')),txt(r.get('Shift Incharge')),txt(r.get('Shift')),
                pd.to_numeric(r.get('S.No.'),errors='coerce'),txt(r.get('Work Order No. / Informed By')),txt(r.get('Crew')),
                txt(r.get('Time Started')),txt(r.get('Equipment Name / Code')),txt(r.get('Job Allotted / Defects Observed')),
                txt(r.get('Actual Work Performed')),txt(r.get('Spares Consumed')),txt(r.get('Time Completed')),
                txt(r.get('Total Time Taken')),txt(r.get('Verification Needed')),txt(r.get('Source Image')),txt(r.get('Notes')),None,now)
            con.execute('''INSERT OR IGNORE INTO activities (activity_id,date,section,shift_incharge,shift,serial_no,work_order_or_informed_by,crew,time_started,equipment_name_or_code,job_allotted_or_defects_observed,actual_work_performed,spares_consumed,time_completed,total_time_taken,verification_needed,source_image,notes,upload_id,created_at) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)''', vals)
        for _, r in pdf.iterrows():
            pid = pd.to_numeric(r.get('Pending ID'), errors='coerce')
            if pd.isna(pid): continue
            sn = pd.to_numeric(r.get('S.No.'),errors='coerce')
            vals=(int(pid),norm_date(r.get('Date')),txt(r.get('Section')),txt(r.get('Shift')),int(sn) if pd.notna(sn) else None,
                txt(r.get('Pending Job Details')),txt(r.get('Status')),txt(r.get('UTD (confirm meaning)')),txt(r.get('Source Image')),
                txt(r.get('Verification Needed')),None,now)
            con.execute('''INSERT OR IGNORE INTO pending_jobs (pending_id,date,section,shift,serial_no,pending_job_details,status,utd,source_image,verification_needed,upload_id,created_at) VALUES (?,?,?,?,?,?,?,?,?,?,?,?)''',vals)
        con.execute("INSERT INTO settings VALUES('legacy_import_complete',?)",(now,))
        return f'Imported {len(adf)} activity rows and {len(pdf)} pending-job rows. Your original Excel workbook was left unchanged.'

def store_photo(raw, name):
    digest=hashlib.sha256(raw).hexdigest()
    with connect() as con:
        old=con.execute('SELECT id FROM uploads WHERE sha256=?',(digest,)).fetchone()
        if old: return int(old['id']), True
    now=datetime.now(); folder=PHOTO_DIR/now.strftime('%Y')/now.strftime('%m'); folder.mkdir(parents=True,exist_ok=True)
    suffix=Path(name).suffix.lower() or '.jpg'; path=folder/f'{now:%Y%m%d_%H%M%S}_{digest[:12]}{suffix}'
    path.write_bytes(raw)
    with connect() as con:
        cur=con.execute('INSERT INTO uploads(sha256,original_name,stored_path,uploaded_at) VALUES(?,?,?,?)',
                        (digest,name,str(path.relative_to(APP_DIR)),now.isoformat(timespec='seconds')))
        return cur.lastrowid,False

def _get_secret(name, default=''):
    val = os.getenv(name, '').strip()
    if val:
        return val
    try:
        return str(st.secrets.get(name, default)).strip()
    except Exception:
        return default

def read_with_ai(raw, mime, retries=4):
    key=_get_secret('GEMINI_API_KEY')
    if not key: raise RuntimeError('GEMINI_API_KEY is missing. Add it to .env locally or Streamlit Secrets in the cloud.')
    prompt='''Read this photographed handwritten industrial shift activity sheet. Return ONLY valid JSON with keys: section, shift_incharge, date (YYYY-MM-DD or empty), shift, activities (array), pending_jobs (array), instruction_if_any, uncertain_fields. Each activity: serial_no, work_order_or_informed_by, crew, time_started, equipment_name_or_code, job_allotted_or_defects_observed, actual_work_performed, spares_consumed, time_completed, total_time_taken, verification_needed, notes. Each pending job: serial_no, pending_job_details, status, utd, verification_needed. Do not guess unreadable handwriting; use empty values and flag uncertainty. Preserve equipment names and abbreviations exactly. Do not calculate duration.'''
    client=genai.Client(api_key=key)
    for attempt in range(retries):
        try:
            response=client.models.generate_content(model=_get_secret('GEMINI_MODEL','gemini-2.5-flash'),
              contents=[types.Part.from_text(text=prompt),types.Part.from_bytes(data=raw,mime_type=mime)],
              config=types.GenerateContentConfig(temperature=0,response_mime_type='application/json',
              system_instruction='Extract handwritten maintenance records carefully. Never invent unreadable information.'))
            if not response.text: raise RuntimeError('AI returned an empty response. Try a clearer photo.')
            data=json.loads(response.text)
            if isinstance(data,list): data=data[0] if data and isinstance(data[0],dict) else {}
            data.setdefault('activities',[]); data.setdefault('pending_jobs',[])
            return data
        except json.JSONDecodeError:
            if attempt==retries-1: raise RuntimeError('AI returned text that could not be read. Try again or use a clearer photo.')
        except Exception as e:
            busy=any(t in str(e) for t in ('429','RESOURCE_EXHAUSTED','503','UNAVAILABLE','overloaded','quota'))
            if busy and attempt<retries-1:
                time.sleep(20*(attempt+1)); continue   # free tier: wait and try again
            raise

def get_data():
    with connect() as con:
        a=pd.read_sql_query('SELECT activity_id,date,section,shift_incharge,shift,serial_no,work_order_or_informed_by,crew,time_started,equipment_name_or_code,job_allotted_or_defects_observed,actual_work_performed,spares_consumed,time_completed,total_time_taken,verification_needed,source_image,notes,upload_id FROM activities ORDER BY activity_id',con)
        p=pd.read_sql_query('SELECT pending_id,date,section,shift,serial_no,pending_job_details,status,utd,source_image,verification_needed,upload_id FROM pending_jobs ORDER BY pending_id',con)
        u=pd.read_sql_query('SELECT * FROM uploads ORDER BY id DESC',con)
    return a,p,u

def _row_fingerprint(values):
    """Stable fingerprint for exact duplicate activity/pending rows."""
    payload = json.dumps([txt(v).casefold() for v in values], ensure_ascii=False, separators=(',', ':'))
    return hashlib.sha256(payload.encode('utf-8')).hexdigest()


def delete_photo_and_linked_records(photo_id):
    """Delete an archived photo and every approved row originating from it."""
    with connect() as con:
        photo = con.execute('SELECT stored_path FROM uploads WHERE id=?', (int(photo_id),)).fetchone()
        if not photo:
            return False, 0, 0
        activities = con.execute('SELECT COUNT(*) FROM activities WHERE upload_id=?', (int(photo_id),)).fetchone()[0]
        pending = con.execute('SELECT COUNT(*) FROM pending_jobs WHERE upload_id=?', (int(photo_id),)).fetchone()[0]
        con.execute('DELETE FROM activities WHERE upload_id=?', (int(photo_id),))
        con.execute('DELETE FROM pending_jobs WHERE upload_id=?', (int(photo_id),))
        con.execute('DELETE FROM uploads WHERE id=?', (int(photo_id),))
        rel = Path(str(photo['stored_path']))
        target = (APP_DIR / rel).resolve()
        if PHOTO_DIR.resolve() in target.parents and target.is_file():
            target.unlink()
    return True, int(activities), int(pending)


def clear_all_local_data(delete_starter_workbook=True):
    """Irreversibly reset app data while preserving code and private API config."""
    # Remove archived images and locally-created backup ZIPs.
    import shutil
    for folder in (PHOTO_DIR, BACKUP_DIR):
        if folder.exists():
            shutil.rmtree(folder)
    # Recreate a clean database with the normal schema.
    if DB_PATH.exists():
        DB_PATH.unlink()
    init_db()
    # Prevent the old starter workbook from silently re-importing its rows.
    with connect() as con:
        con.execute("INSERT OR REPLACE INTO settings(setting_key,setting_value) VALUES('legacy_import_complete',?)",
                    (datetime.now().isoformat(timespec='seconds'),))
    MASTER_XLSX.unlink(missing_ok=True)
    if delete_starter_workbook and LEGACY_XLSX.exists():
        LEGACY_XLSX.unlink()
    # Clear widget/session values at the top of the next Streamlit rerun,
    # before those widgets are instantiated again.
    st.session_state['_reset_clear_pending'] = True


def save_reviewed(data, source, upload_id):
    now=datetime.now().isoformat(timespec='seconds')
    with connect() as con:
        aid=int(con.execute('SELECT COALESCE(MAX(activity_id),0)+1 FROM activities').fetchone()[0])
        asn=int(con.execute('SELECT COALESCE(MAX(serial_no),0)+1 FROM activities').fetchone()[0])
        existing_activity = set()
        for old in con.execute('SELECT date,section,shift,serial_no,work_order_or_informed_by,crew,time_started,equipment_name_or_code,job_allotted_or_defects_observed,actual_work_performed,spares_consumed,time_completed,total_time_taken,verification_needed,notes FROM activities'):
            existing_activity.add(_row_fingerprint(tuple(old)))
        n_a=0; duplicate_a=0
        for item in data.get('activities',[]):
            supplied_serial=pd.to_numeric(item.get('serial_no'),errors='coerce')
            row_serial=int(supplied_serial) if pd.notna(supplied_serial) else asn
            fingerprint = _row_fingerprint((norm_date(data.get('date')),txt(data.get('section')),txt(data.get('shift')),row_serial,
                txt(item.get('work_order_or_informed_by')),txt(item.get('crew')),txt(item.get('time_started')),
                txt(item.get('equipment_name_or_code')),txt(item.get('job_allotted_or_defects_observed')),
                txt(item.get('actual_work_performed')),txt(item.get('spares_consumed')),txt(item.get('time_completed')),
                txt(item.get('total_time_taken')),
                'YES - review' if str(item.get('verification_needed','')).lower() in ['true','1','yes'] else 'No',
                txt(item.get('notes'))+(' | Instruction: '+txt(data.get('instruction_if_any')) if txt(data.get('instruction_if_any')) else '')))
            if fingerprint in existing_activity:
                duplicate_a += 1
                continue
            existing_activity.add(fingerprint)
            vals=(aid,norm_date(data.get('date')),txt(data.get('section')),txt(data.get('shift_incharge')),txt(data.get('shift')),row_serial,
              txt(item.get('work_order_or_informed_by')),txt(item.get('crew')),txt(item.get('time_started')),
              txt(item.get('equipment_name_or_code')),txt(item.get('job_allotted_or_defects_observed')),
              txt(item.get('actual_work_performed')),txt(item.get('spares_consumed')),txt(item.get('time_completed')),
              txt(item.get('total_time_taken')),'YES - review' if str(item.get('verification_needed','')).lower() in ['true','1','yes'] else 'No',
              source,txt(item.get('notes'))+(' | Instruction: '+txt(data.get('instruction_if_any')) if txt(data.get('instruction_if_any')) else ''),upload_id,now)
            con.execute('''INSERT INTO activities (activity_id,date,section,shift_incharge,shift,serial_no,work_order_or_informed_by,crew,time_started,equipment_name_or_code,job_allotted_or_defects_observed,actual_work_performed,spares_consumed,time_completed,total_time_taken,verification_needed,source_image,notes,upload_id,created_at) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)''',vals)
            aid+=1;asn=max(asn+1,row_serial+1);n_a+=1
        pid=int(con.execute('SELECT COALESCE(MAX(pending_id),0)+1 FROM pending_jobs').fetchone()[0])
        psn=int(con.execute('SELECT COALESCE(MAX(serial_no),0)+1 FROM pending_jobs').fetchone()[0]); n_p=0; duplicate_p=0
        existing_pending = set()
        for old in con.execute('SELECT date,section,shift,serial_no,pending_job_details,status,utd FROM pending_jobs'):
            existing_pending.add(_row_fingerprint(tuple(old)))
        for item in data.get('pending_jobs',[]):
            supplied_serial=pd.to_numeric(item.get('serial_no'),errors='coerce')
            row_serial=int(supplied_serial) if pd.notna(supplied_serial) else psn
            fingerprint = _row_fingerprint((norm_date(data.get('date')),txt(data.get('section')),txt(data.get('shift')),row_serial,
                txt(item.get('pending_job_details')),txt(item.get('status')) or 'Not specified',txt(item.get('utd'))))
            if fingerprint in existing_pending:
                duplicate_p += 1
                continue
            existing_pending.add(fingerprint)
            vals=(pid,norm_date(data.get('date')),txt(data.get('section')),txt(data.get('shift')),row_serial,
              txt(item.get('pending_job_details')),txt(item.get('status')) or 'Not specified',txt(item.get('utd')),source,
              'YES - review' if str(item.get('verification_needed','')).lower() in ['true','1','yes'] else 'No',upload_id,now)
            con.execute('''INSERT INTO pending_jobs (pending_id,date,section,shift,serial_no,pending_job_details,status,utd,source_image,verification_needed,upload_id,created_at) VALUES (?,?,?,?,?,?,?,?,?,?,?,?)''',vals)
            pid+=1;psn=max(psn+1,row_serial+1);n_p+=1
        if upload_id: con.execute("UPDATE uploads SET saved_at=?,ai_status='Approved and saved',draft_json=NULL WHERE id=?",(now,upload_id))
    return n_a,n_p,duplicate_a,duplicate_p

def shift_key(v):
    t=txt(v).upper(); m=re.search(r'\b([ABC])\b',t)
    return m.group(1) if m else t

def daily_summary(a,p):
    cols=['Date','Shift A','Shift B','Shift C','Other / Unspecified Shift','Total Activities','Shifts Without Records','Pending Jobs Logged']
    dates=set()
    if len(a): dates|=set(a['date'].dropna().astype(str))
    if len(p): dates|=set(p['date'].dropna().astype(str))
    rows=[]
    for d in sorted([x for x in dates if x],reverse=True):
        ad=a[a['date'].astype(str)==d] if len(a) else a
        sk=ad['shift'].map(shift_key) if len(ad) else pd.Series(dtype=str)
        cnt={L:int((sk==L).sum()) for L in 'ABC'}
        rows.append({'Date':d,'Shift A':cnt['A'],'Shift B':cnt['B'],'Shift C':cnt['C'],
            'Other / Unspecified Shift':int(len(ad)-sum(cnt.values())),'Total Activities':int(len(ad)),
            'Shifts Without Records':', '.join(L for L in 'ABC' if not cnt[L]) or 'None',
            'Pending Jobs Logged':int((p['date'].astype(str)==d).sum()) if len(p) else 0})
    return pd.DataFrame(rows,columns=cols)

def export_excel(a=None,p=None, selected_a=None, selected_p=None):
    if a is None or p is None: a,p,_=get_data()
    a=a.copy(); p=p.copy()
    summary=daily_summary(a,p)
    if selected_a: a=a[[c for c in selected_a if c in a.columns]]
    if selected_p: p=p[[c for c in selected_p if c in p.columns]]
    a=a.drop(columns=['upload_id'],errors='ignore'); p=p.drop(columns=['upload_id'],errors='ignore')
    a=a.rename(columns=ACTIVITY_LABELS); p=p.rename(columns=PENDING_LABELS)
    from io import BytesIO
    out=BytesIO()
    with pd.ExcelWriter(out,engine='openpyxl') as w:
        a.to_excel(w,sheet_name='Activities',index=False); p.to_excel(w,sheet_name='Pending Jobs',index=False)
        summary.to_excel(w,sheet_name='Daily Summary',index=False)
        for ws in w.book.worksheets:
            ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions
            for col in ws.columns:
                letter=col[0].column_letter
                ws.column_dimensions[letter].width=min(max(max(len(str(c.value or '')) for c in col)+2,12),42)
    return out.getvalue()

def sync_excel():
    """Rewrite Shift_Activity_Master.xlsx (in the project folder) from the database."""
    tmp=APP_DIR/'Shift_Activity_Master.tmp'
    try:
        tmp.write_bytes(export_excel()); os.replace(tmp,MASTER_XLSX)
        st.session_state['sync_msg']=(True,f'Excel file updated: {MASTER_XLSX.name}')
    except PermissionError:
        tmp.unlink(missing_ok=True)
        st.session_state['sync_msg']=(False,f'{MASTER_XLSX.name} is open in Excel, so it could not be updated. Close it and press "Update Excel file now" on the Excel Data tab. Your data is safe in the database.')
    except Exception as e:
        tmp.unlink(missing_ok=True); st.session_state['sync_msg']=(False,f'Could not update the Excel file: {e}')

def import_workbook(src):
    """Add rows from an older workbook (sheets 'Activities' and 'Pending Jobs'); exact duplicates are skipped."""
    adf=pd.read_excel(src,sheet_name='Activities').fillna(''); pdf=pd.read_excel(src,sheet_name='Pending Jobs').fillna('')
    now=datetime.now().isoformat(timespec='seconds'); na=npj=0
    with connect() as con:
        aid=int(con.execute('SELECT COALESCE(MAX(activity_id),0)+1 FROM activities').fetchone()[0])
        pid=int(con.execute('SELECT COALESCE(MAX(pending_id),0)+1 FROM pending_jobs').fetchone()[0])
        seen={_row_fingerprint(tuple(o)) for o in con.execute('SELECT date,section,shift,serial_no,work_order_or_informed_by,crew,time_started,equipment_name_or_code,job_allotted_or_defects_observed,actual_work_performed,spares_consumed,time_completed,total_time_taken,verification_needed,notes FROM activities')}
        seenp={_row_fingerprint(tuple(o)) for o in con.execute('SELECT date,section,shift,serial_no,pending_job_details,status,utd FROM pending_jobs')}
        for _,r in adf.iterrows():
            sn=pd.to_numeric(r.get('S.No.'),errors='coerce'); sn=int(sn) if pd.notna(sn) else None
            core=(norm_date(r.get('Date')),txt(r.get('Section')),txt(r.get('Shift')),sn,txt(r.get('Work Order No. / Informed By')),txt(r.get('Crew')),
                txt(r.get('Time Started')),txt(r.get('Equipment Name / Code')),txt(r.get('Job Allotted / Defects Observed')),txt(r.get('Actual Work Performed')),
                txt(r.get('Spares Consumed')),txt(r.get('Time Completed')),txt(r.get('Total Time Taken')),txt(r.get('Verification Needed')),txt(r.get('Notes')))
            fp=_row_fingerprint(core)
            if fp in seen or not any(txt(x) for x in core[4:12]): continue
            seen.add(fp)
            con.execute('INSERT INTO activities (activity_id,date,section,shift_incharge,shift,serial_no,work_order_or_informed_by,crew,time_started,equipment_name_or_code,job_allotted_or_defects_observed,actual_work_performed,spares_consumed,time_completed,total_time_taken,verification_needed,source_image,notes,upload_id,created_at) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)',
                (aid,core[0],core[1],txt(r.get('Shift Incharge')),core[2],sn,*core[4:14],txt(r.get('Source Image')),core[14],None,now)); aid+=1; na+=1
        for _,r in pdf.iterrows():
            sn=pd.to_numeric(r.get('S.No.'),errors='coerce'); sn=int(sn) if pd.notna(sn) else None
            core=(norm_date(r.get('Date')),txt(r.get('Section')),txt(r.get('Shift')),sn,txt(r.get('Pending Job Details')),txt(r.get('Status')) or 'Not specified',txt(r.get('UTD (confirm meaning)') or r.get('UTD')))
            fp=_row_fingerprint(core)
            if fp in seenp or not core[4]: continue
            seenp.add(fp)
            con.execute('INSERT INTO pending_jobs (pending_id,date,section,shift,serial_no,pending_job_details,status,utd,source_image,verification_needed,upload_id,created_at) VALUES (?,?,?,?,?,?,?,?,?,?,?,?)',
                (pid,core[0],core[1],core[2],sn,core[4],core[5],core[6],txt(r.get('Source Image')),txt(r.get('Verification Needed')),None,now)); pid+=1; npj+=1
    return na,npj

# ----- review-queue helpers (drafts survive a browser refresh) -----
def set_draft(uid,draft):
    with connect() as con:
        con.execute("UPDATE uploads SET draft_json=?,extracted_at=?,ai_status='AI read' WHERE id=?",
                    (json.dumps(draft,ensure_ascii=False),datetime.now().isoformat(timespec='seconds'),int(uid)))

def get_queue():
    with connect() as con:
        return pd.read_sql_query("SELECT id,original_name,stored_path,uploaded_at,draft_json FROM uploads WHERE ai_status='AI read' AND draft_json IS NOT NULL AND draft_json!='' ORDER BY id",con)

def clear_widget_state(uid):
    for k in list(st.session_state.keys()):
        if k.endswith(f'_{uid}'): st.session_state.pop(k,None)

def mime_of(name):
    return {'.png':'image/png','.jpg':'image/jpeg','.jpeg':'image/jpeg'}.get(Path(name).suffix.lower(),'image/jpeg')

def daily_backup_if_needed():
    today=date.today().isoformat()
    with connect() as con:
        counts = con.execute('SELECT (SELECT COUNT(*) FROM activities) + (SELECT COUNT(*) FROM pending_jobs) + (SELECT COUNT(*) FROM uploads)').fetchone()[0]
        if not counts:
            return  # Do not create a backup archive on a genuinely empty first run/reset.
        row=con.execute("SELECT backup_at FROM backup_log WHERE status='Success' ORDER BY id DESC LIMIT 1").fetchone()
    if not row or str(row['backup_at'])[:10] != today:
        make_backup()

def make_backup():
    stamp=datetime.now().strftime('%Y%m%d_%H%M%S'); target=BACKUP_DIR/f'shift_activity_backup_{stamp}.zip'
    with connect() as source:
        with tempfile.NamedTemporaryFile(suffix='.sqlite',delete=False,dir=BACKUP_DIR) as tmp: temp_db=Path(tmp.name)
        dest=sqlite3.connect(temp_db); source.backup(dest); dest.close()
    try:
        with zipfile.ZipFile(target,'w',zipfile.ZIP_DEFLATED) as z:
            z.write(temp_db,arcname='shift_activity.db')
            if PHOTO_DIR.exists():
                for f in PHOTO_DIR.rglob('*'):
                    if f.is_file(): z.write(f,arcname=str(Path('photos')/f.relative_to(PHOTO_DIR)))
            if LEGACY_XLSX.exists(): z.write(LEGACY_XLSX,arcname=LEGACY_XLSX.name)
        with connect() as con: con.execute('INSERT INTO backup_log(backup_at,backup_file,status,details) VALUES(?,?,?,?)',(datetime.now().isoformat(timespec='seconds'),str(target),'Success','Manual backup'))
        return target
    finally: temp_db.unlink(missing_ok=True)

# First launch: import legacy workbook exactly once; never overwrite it.
init_db()
if st.session_state.get('_reset_clear_pending'):
    for _key in list(st.session_state.keys()):
        if _key not in ('startup_done', '_reset_clear_pending'):
            st.session_state.pop(_key, None)
    st.session_state.pop('_reset_clear_pending', None)
if 'startup_done' not in st.session_state:
    st.session_state['startup_message']=import_legacy_excel_once()
    try:
        daily_backup_if_needed()
        st.session_state['daily_backup_message']='Daily backup checked.'
    except Exception as backup_error:
        st.session_state['daily_backup_message']=f'Daily backup warning: {backup_error}'
    sync_excel()
    st.session_state['startup_done']=True
if st.session_state.get('startup_message'): st.info(st.session_state['startup_message'])
if st.session_state.get('daily_backup_message'): st.caption(st.session_state['daily_backup_message'])
_sm=st.session_state.pop('sync_msg',None)
if _sm: (st.success if _sm[0] else st.warning)(_sm[1])

photo_tab, dash_tab, excel_tab, backup_tab, help_tab = st.tabs([
    '1. Photo + Read AI','2. Dashboard','3. Excel Data','4. Backup','5. Help'
])

with photo_tab:
    st.subheader('Step 1 — Upload photos (as many as you like)')
    st.write('Add all the photos together — for example the 3 shift sheets of the day, or a whole week. Each photo is archived and read by AI. Then check each one in the review queue below.')
    if st.session_state.get('batch_results'):
        st.markdown('**Last batch result**')
        st.dataframe(pd.DataFrame(st.session_state.pop('batch_results'),columns=['Photo','Result']),**_w(),hide_index=True)
    uploads=st.file_uploader('Choose photo(s)',type=['jpg','jpeg','png'],accept_multiple_files=True,key=f"photo_uploads_{st.session_state.get('uploader_n',0)}")
    if uploads:
        st.caption(f'{len(uploads)} photo(s) selected.')
        cols=st.columns(min(4,len(uploads)))
        for i,f in enumerate(uploads[:12]):
            with cols[i%len(cols)]: st.image(f,caption=f.name,**_w())
        if len(uploads)>12: st.caption(f'… and {len(uploads)-12} more.')
        if st.button(f'Archive and read all {len(uploads)} photo(s) with AI',type='primary',key='read_all'):
            results=[]; bar=st.progress(0.0,text='Starting…')
            for i,f in enumerate(uploads):
                bar.progress(i/len(uploads),text=f'Reading {i+1} of {len(uploads)}: {f.name}')
                try:
                    raw=f.getvalue(); uid,dup=store_photo(raw,f.name)
                    with connect() as con: row=con.execute('SELECT ai_status,draft_json FROM uploads WHERE id=?',(uid,)).fetchone()
                    if row['ai_status']=='Approved and saved': results.append((f.name,'Skipped — this exact photo was already saved earlier'))
                    elif row['ai_status']=='AI read' and row['draft_json']: results.append((f.name,'Already waiting in the review queue'))
                    else:
                        set_draft(uid,read_with_ai(raw,f.type or mime_of(f.name))); results.append((f.name,'Read OK — ready to review'))
                        if i<len(uploads)-1: time.sleep(3)   # be gentle with the free-tier rate limit
                except Exception as e: results.append((f.name,f'FAILED: {e}'))
            bar.progress(1.0,text='Done')
            st.session_state['batch_results']=results
            st.session_state['uploader_n']=st.session_state.get('uploader_n',0)+1   # clears the upload box
            st.rerun()

    st.divider()
    st.subheader('Step 2 — Review, correct and approve')
    if st.session_state.get('flash'): st.success(st.session_state.pop('flash'))
    queue=get_queue()
    if queue.empty:
        st.caption('Nothing waiting for review. Upload photos above.')
    else:
        ids=queue['id'].astype(int).tolist()
        names={int(r.id):f'Photo #{int(r.id)} — {r.original_name}' for r in queue.itertuples()}
        uid=st.selectbox(f'{len(ids)} photo(s) waiting for your review',ids,format_func=lambda i:names[i],key='review_choice')
        qrow=queue[queue['id']==uid].iloc[0]; draft=json.loads(qrow['draft_json'])
        img_col,form_col=st.columns([1,2])
        with img_col:
            img_path=APP_DIR/str(qrow['stored_path'])
            if img_path.exists(): st.image(str(img_path),caption='Original photo (use the fullscreen icon to zoom)',**_w())
            else: st.caption('Photo file not found.')
        with form_col:
            st.warning('Compare every field with the paper. Nothing goes into Excel until you approve.')
            c1,c2,c3=st.columns(3)
            with c1:
                f_section=st.text_input('Section',value=txt(draft.get('section')),key=f'sec_{uid}')
                f_date=st.text_input('Date (YYYY-MM-DD)',value=norm_date(draft.get('date')),key=f'date_{uid}')
            with c2:
                f_incharge=st.text_input('Shift Incharge',value=txt(draft.get('shift_incharge')),key=f'inc_{uid}')
                f_shift=st.text_input('Shift (A / B / C)',value=txt(draft.get('shift')),key=f'shift_{uid}')
            with c3: f_instr=st.text_input('Instruction (if any)',value=txt(draft.get('instruction_if_any')),key=f'instr_{uid}')
            a_cols=['serial_no','work_order_or_informed_by','crew','time_started','equipment_name_or_code','job_allotted_or_defects_observed','actual_work_performed','spares_consumed','time_completed','total_time_taken','verification_needed','notes']
            p_cols=['serial_no','pending_job_details','status','utd','verification_needed']
            st.markdown('#### Main activity rows — edit cells, add or delete rows')
            adf=pd.DataFrame(draft.get('activities',[])).reindex(columns=a_cols)
            f_acts=st.data_editor(adf,num_rows='dynamic',**_w(),key=f'acted_{uid}').fillna('').to_dict('records')
            st.markdown('#### Pending job rows — edit cells, add or delete rows')
            pdf=pd.DataFrame(draft.get('pending_jobs',[])).reindex(columns=p_cols)
            f_pend=st.data_editor(pdf,num_rows='dynamic',**_w(),key=f'pended_{uid}').fillna('').to_dict('records')
            if draft.get('uncertain_fields'): st.info('AI uncertainty notes: '+str(draft['uncertain_fields']))

            iso=norm_date(f_date); skey=shift_key(f_shift)
            date_ok=bool(re.fullmatch(r'\d{4}-\d{2}-\d{2}',iso))
            if not date_ok: st.error('Enter the date as YYYY-MM-DD (for example 2026-11-12). It is needed to file the shift correctly.')
            if skey not in ('A','B','C'): st.warning('Shift is not A, B or C — it will be saved exactly as typed.')
            anyway=True
            if date_ok:
                with connect() as con:
                    already=con.execute("SELECT COUNT(*) FROM activities WHERE date=? AND UPPER(TRIM(shift))=? AND COALESCE(upload_id,0)!=?",(iso,skey,int(uid))).fetchone()[0]
                if already:
                    st.warning(f'{already} activity row(s) for {iso}, shift {skey} are already saved from another photo. Tick below only if this is a different sheet.')
                    anyway=st.checkbox('Add anyway',key=f'anyway_{uid}')
            approved=st.checkbox('I checked the photo and confirm the information above is correct.',key=f'ok_{uid}')
            b1,b2,b3=st.columns(3)
            if b1.button('✅ Approve and add to Excel',type='primary',disabled=not(approved and date_ok and anyway),key=f'save_{uid}'):
                try:
                    data={'section':f_section,'shift_incharge':f_incharge,'date':iso,'shift':skey if skey in ('A','B','C') else txt(f_shift),
                          'instruction_if_any':f_instr,'activities':f_acts,'pending_jobs':f_pend}
                    na,npj,da,dp=save_reviewed(data,qrow['original_name'],int(uid))
                    sync_excel(); clear_widget_state(uid)
                    st.session_state['flash']=f'Saved {na} activity row(s) and {npj} pending-job row(s) for {iso}, shift {data["shift"]}. Skipped {da}+{dp} exact duplicates.'
                    st.rerun()
                except Exception as e: st.error(f'Could not save: {e}')
            if b2.button('🔄 Read this photo again',key=f'reread_{uid}'):
                try:
                    with st.spinner('Reading again…'): set_draft(uid,read_with_ai(img_path.read_bytes(),mime_of(img_path.name)))
                    clear_widget_state(uid); st.rerun()
                except Exception as e: st.error(f'Could not read again: {e}')
            if b3.button('🗑 Discard this reading (keep photo)',key=f'discard_{uid}'):
                with connect() as con: con.execute("UPDATE uploads SET draft_json=NULL,ai_status='Uploaded' WHERE id=?",(int(uid),))
                clear_widget_state(uid); st.rerun()

    st.divider()
    st.markdown('#### Archived photo management')
    _,_,photo_rows=get_data()
    if photo_rows.empty:
        st.caption('No archived photos yet.')
    else:
        st.dataframe(photo_rows[['id','original_name','uploaded_at','ai_status']],**_w(),hide_index=True)
        with st.expander('Delete an archived photo'):
            photo_id=st.selectbox('Choose photo ID',photo_rows['id'].astype(int).tolist(),key='photo_delete_id')
            photo_row=photo_rows[photo_rows['id']==photo_id].iloc[0]
            _a,_p,_=get_data()
            linked_a=int((_a['upload_id']==photo_id).sum()); linked_p=int((_p['upload_id']==photo_id).sum())
            st.warning(f'Deleting this photo will also delete its linked approved rows: {linked_a} activity row(s), {linked_p} pending-job row(s).')
            photo_confirm=st.checkbox(f'Confirm deleting photo {photo_row["original_name"]} and its linked rows',key='photo_delete_confirm')
            if st.button('Delete photo and linked records',disabled=not photo_confirm,key='delete_archived_photo'):
                ok, da, dp = delete_photo_and_linked_records(int(photo_id)); sync_excel()
                st.success(f'Photo deleted. Also deleted {da} activity row(s) and {dp} pending-job row(s).')
                st.rerun()

with dash_tab:
    a,p,_=get_data(); total=len(a); need=int(a.get('verification_needed',pd.Series(dtype=str)).astype(str).str.upper().str.startswith('YES').sum()) if total else 0
    done=int(p.get('status',pd.Series(dtype=str)).astype(str).str.lower().eq('completed').sum()) if len(p) else 0
    pending=max(len(p)-done,0)
    st.subheader('Shift activity overview')
    m1,m2,m3,m4=st.columns(4); m1.metric('TOTAL ACTIVITIES',f'{total:,}'); m2.metric('PENDING JOBS',f'{pending:,}'); m3.metric('COMPLETED JOBS',f'{done:,}'); m4.metric('NEED VERIFICATION',f'{need:,}')
    st.markdown('#### Shift coverage — last 14 days')
    _sk=a['shift'].map(shift_key) if len(a) else pd.Series(dtype=str)
    cov=[]
    for i in range(14):
        d=(date.today()-timedelta(days=i)).isoformat(); row={'Date':d}
        for L in 'ABC':
            n=int(((a['date'].astype(str)==d)&(_sk==L)).sum()) if len(a) else 0
            row[f'Shift {L}']=f'✅ {n} rows' if n else '❌ not added'
        cov.append(row)
    st.dataframe(pd.DataFrame(cov),**_w(),hide_index=True)
    if a.empty: st.info('No approved activity records yet. Upload a photo in the first page and approve the AI reading.')
    else:
        left,right=st.columns(2)
        with left:
            st.markdown('#### Activities by equipment')
            eq=a['equipment_name_or_code'].fillna('').replace('', 'Not recorded').value_counts().head(10)
            st.bar_chart(eq)
        with right:
            st.markdown('#### Activities over time')
            dates=pd.to_datetime(a['date'],errors='coerce'); trend=dates.dropna().dt.to_period('M').astype(str).value_counts().sort_index()
            if not trend.empty: st.line_chart(trend)
            else: st.caption('A time trend appears after records contain valid dates.')
        st.markdown('#### Latest activity records')
        st.dataframe(a.tail(10).drop(columns=['upload_id'],errors='ignore').rename(columns=ACTIVITY_LABELS),**_w(),hide_index=True)
    st.markdown('#### Open pending jobs')
    if p.empty: st.caption('No pending jobs recorded.')
    else:
        op=p[p['status'].astype(str).str.lower().ne('completed')]
        st.dataframe(op.rename(columns=PENDING_LABELS),**_w(),hide_index=True)

with excel_tab:
    a,p,u=get_data(); st.subheader('Excel records — review, edit and delete')
    st.caption(f'The file **{MASTER_XLSX.name}** in the project folder is updated automatically every time you approve, edit or delete data.')
    fc1,fc2,fc3=st.columns([1,1,2])
    view=fc1.selectbox('Period',['All time','Today','Last 7 days','Last 30 days','Custom range'],key='xl_period')
    shift_pick=fc2.multiselect('Shift',['A','B','C'],key='xl_shift')
    rng=fc3.date_input('From – To',value=(date.today()-timedelta(days=7),date.today()),key='xl_range') if view=='Custom range' else None
    def apply_filters(df):
        if df.empty: return df
        dt=pd.to_datetime(df['date'],errors='coerce'); keep=pd.Series(True,index=df.index); t0=pd.Timestamp(date.today())
        if view=='Today': keep&=dt==t0
        elif view=='Last 7 days': keep&=dt>=t0-pd.Timedelta(days=6)
        elif view=='Last 30 days': keep&=dt>=t0-pd.Timedelta(days=29)
        elif view=='Custom range' and rng and len(rng)==2: keep&=(dt>=pd.Timestamp(rng[0]))&(dt<=pd.Timestamp(rng[1]))
        if shift_pick: keep&=df['shift'].map(shift_key).isin(shift_pick)
        return df[keep]
    a=apply_filters(a); p=apply_filters(p)
    query=st.text_input('Search all activity and pending-job fields')
    if query:
        a=a[a.astype(str).apply(lambda c:c.str.contains(query,case=False,na=False)).any(axis=1)]
        p=p[p.astype(str).apply(lambda c:c.str.contains(query,case=False,na=False)).any(axis=1)]
    st.markdown('#### Activities')
    if a.empty: st.info('No matching activity rows.')
    else:
        edited_activities=st.data_editor(a,disabled=['activity_id','upload_id'],**_w(),hide_index=True,key='excel_activity_editor')
        if st.button('Save activity table edits',type='primary',key='save_activity_edits'):
            editable=[c for c in ACTIVITY_FIELDS if c in edited_activities.columns]
            with connect() as con:
                for _,row in edited_activities.iterrows():
                    assignments=','.join(f'{c}=?' for c in editable)
                    values=[txt(row[c]) for c in editable]+[int(row['activity_id'])]
                    con.execute(f'UPDATE activities SET {assignments} WHERE activity_id=?',values)
            sync_excel(); st.success('Activity edits saved.')
            st.rerun()
        ids=a['activity_id'].astype(int).tolist()
        with st.expander('Delete an individual activity row'):
            chosen=st.selectbox('Select Activity ID',ids,key='delete_activity_id')
            sure=st.checkbox(f'Confirm permanent deletion of Activity ID {chosen}',key='confirm_delete_activity')
            if st.button('Delete selected activity row',disabled=not sure):
                with connect() as con: con.execute('DELETE FROM activities WHERE activity_id=?',(int(chosen),))
                sync_excel(); st.success(f'Activity {chosen} deleted. Other rows and original photos were not changed.'); st.rerun()
    st.markdown('#### Pending jobs')
    if p.empty: st.info('No matching pending-job rows.')
    else:
        edited_pending=st.data_editor(p,disabled=['pending_id','upload_id'],**_w(),hide_index=True,key='excel_pending_editor')
        if st.button('Save pending-job table edits',type='primary',key='save_pending_edits'):
            editable=[c for c in PENDING_FIELDS if c in edited_pending.columns]
            with connect() as con:
                for _,row in edited_pending.iterrows():
                    assignments=','.join(f'{c}=?' for c in editable)
                    values=[txt(row[c]) for c in editable]+[int(row['pending_id'])]
                    con.execute(f'UPDATE pending_jobs SET {assignments} WHERE pending_id=?',values)
            sync_excel(); st.success('Pending-job edits saved.')
            st.rerun()
        ids=p['pending_id'].astype(int).tolist()
        with st.expander('Delete an individual pending-job row'):
            chosen=st.selectbox('Select Pending ID',ids,key='delete_pending_id')
            sure=st.checkbox(f'Confirm permanent deletion of Pending ID {chosen}',key='confirm_delete_pending')
            if st.button('Delete selected pending-job row',disabled=not sure,key='delete_pending_button'):
                with connect() as con: con.execute('DELETE FROM pending_jobs WHERE pending_id=?',(int(chosen),))
                sync_excel(); st.success(f'Pending job {chosen} deleted.'); st.rerun()
    st.divider()
    st.markdown('#### Delete a complete column of stored values')
    st.caption('This clears the selected field for every record in the chosen table. It does not remove required database structure.')
    clear_table=st.selectbox('Choose table', ['Activities','Pending Jobs'], key='clear_column_table')
    clear_fields=ACTIVITY_FIELDS if clear_table=='Activities' else PENDING_FIELDS
    clear_field=st.selectbox('Choose field to clear', clear_fields, format_func=lambda x: (ACTIVITY_LABELS if clear_table=='Activities' else PENDING_LABELS).get(x,x), key='clear_column_field')
    clear_confirm=st.checkbox(f'Confirm clearing all values in {clear_field}',key='clear_column_confirm')
    if st.button('Clear this column for all records',disabled=not clear_confirm,key='clear_column_button'):
        table='activities' if clear_table=='Activities' else 'pending_jobs'
        # Only allow known app-managed columns; never interpolate user-provided SQL.
        allowed=set(ACTIVITY_FIELDS if table=='activities' else PENDING_FIELDS)
        if clear_field in allowed and clear_field not in ('date','serial_no'):
            with connect() as con:
                con.execute(f'UPDATE {table} SET {clear_field}=NULL')
            sync_excel(); st.success(f'Cleared {clear_field} for all {clear_table.lower()} records.')
            st.rerun()
        else:
            st.error('This essential field cannot be cleared for every record.')

    st.divider()
    st.markdown('#### Choose which columns appear in the downloaded Excel file')
    st.caption('Uncheck a column to leave it out of this export only. This does not destroy stored data or change the AI fields.')
    a_all=[c for c in ACTIVITY_FIELDS if c in get_data()[0].columns]
    p_all=[c for c in PENDING_FIELDS if c in get_data()[1].columns]
    a_selected=st.multiselect('Activity columns',a_all,default=a_all,format_func=lambda x:ACTIVITY_LABELS.get(x,x))
    p_selected=st.multiselect('Pending-job columns',p_all,default=p_all,format_func=lambda x:PENDING_LABELS.get(x,x))
    XL='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    d1,d2,d3=st.columns(3)
    d1.download_button('⬇ Download full Excel (all records)',data=export_excel(selected_a=a_selected,selected_p=p_selected),file_name=EXPORT_NAME,mime=XL,type='primary')
    d2.download_button('⬇ Download only what is shown above',data=export_excel(a=a,p=p,selected_a=a_selected,selected_p=p_selected),file_name='Shift_Activity_Filtered.xlsx',mime=XL)
    if d3.button('Update Excel file now',key='sync_now'): sync_excel(); st.rerun()

    st.divider()
    with st.expander('Import rows from an older Excel file (one-time, optional)'):
        st.caption('Upload an older workbook that has sheets named Activities and Pending Jobs. Exact duplicates are skipped.')
        old_xl=st.file_uploader('Old Excel file',type=['xlsx'],key='import_old_xlsx')
        if old_xl and st.button('Import into the database',key='import_old_btn'):
            try:
                na_,np_=import_workbook(old_xl); sync_excel()
                st.success(f'Imported {na_} activity row(s) and {np_} pending-job row(s).'); st.rerun()
            except Exception as e: st.error(f'Import failed: {e}')

with backup_tab:
    st.subheader('One-click backup')
    st.write('Create a ZIP backup containing the local database, all archived photos, and the original starter workbook (if present).')
    st.caption(f'Local photo folder: {PHOTO_DIR}\n\nLocal backup folder: {BACKUP_DIR}')
    if st.button('Create backup now',type='primary'):
        try:
            path=make_backup(); st.session_state['latest_backup']=str(path); st.success(f'Backup created: {path.name}')
        except Exception as e: st.error(f'Backup failed: {e}')
    latest=st.session_state.get('latest_backup')
    if latest and Path(latest).exists():
        st.download_button('Download this backup ZIP to my laptop',data=Path(latest).read_bytes(),file_name=Path(latest).name,mime='application/zip')
    with connect() as con:
        logs=pd.read_sql_query('SELECT backup_at,backup_file,status,details FROM backup_log ORDER BY id DESC LIMIT 20',con)
        photos=pd.read_sql_query('SELECT id,original_name,uploaded_at,ai_status,stored_path FROM uploads ORDER BY id DESC',con)
    st.markdown('#### Recent backups'); st.dataframe(logs,**_w(),hide_index=True)
    st.markdown('#### Archived photos')
    if photos.empty: st.caption('No photos archived yet.')
    else: st.dataframe(photos,**_w(),hide_index=True)
    st.info('The backup ZIP is also saved in the local backups folder. Your browser may ask where to save the downloaded copy.')

    st.divider()
    st.markdown('### Delete Everything / Start Fresh')
    st.error('This is permanent. It deletes all activity rows, pending jobs, archived photos, local backup ZIPs, backup history, and the starter Excel workbook if selected. Your app.py, requirements.txt, and .env API key file are kept.')
    remove_starter=st.checkbox('Also permanently delete the starter Excel workbook (recommended for a true zero-data reset)',value=True,key='reset_remove_starter')
    reset_phrase=st.text_input('Type DELETE EVERYTHING to enable the reset',key='reset_phrase')
    reset_ack=st.checkbox('I understand this cannot be undone and I want the app to return to zero data.',key='reset_ack')
    if st.button('DELETE EVERYTHING AND START FRESH',type='primary',disabled=not (reset_phrase.strip()=='DELETE EVERYTHING' and reset_ack),key='full_reset_button'):
        try:
            clear_all_local_data(delete_starter_workbook=remove_starter)
            st.success('Reset complete. The app now has zero activity records, zero pending jobs, zero archived photos, and zero local backups. The old starter workbook will not be re-imported.')
            st.rerun()
        except Exception as e:
            st.error(f'Reset could not be completed fully: {e}')

with help_tab:
    st.subheader('Help — step by step')
    st.markdown('''
**First-time setup**
1. Put `app.py`, `requirements.txt`, `.env`, and (if you have it) `Shift_Activity_Automation_Starter.xlsx` in one folder.
2. In `.env`, add `GEMINI_API_KEY=your_private_api_key` (do not share this key).
3. Open Command Prompt in that folder and install the packages using the commands provided with these files.
4. Run `py -m streamlit run app.py` and open `http://localhost:8501`.

**Daily use**
1. Open **Photo + Read AI**, add as many photos as you like (e.g. the 3 shift sheets of the day) and click **Archive and read all photos with AI**.
2. In **Step 2 — Review**, pick a photo from the queue, compare it with the paper, and correct any AI mistakes (date and shift A/B/C are required).
3. Tick the approval box and click **Approve and add to Excel**. The file `Shift_Activity_Master.xlsx` is updated automatically. Repeat for the next photo in the queue. Photos waiting for review are kept even if you close the browser.
4. Open **Dashboard** to view totals and charts.
5. Open **Excel Data** to search records and download the Excel workbook. Use the delete controls only after checking the selected ID.
6. Open **Backup**, click **Create backup now**, then click **Download this backup ZIP to my laptop**. Use **Delete Everything / Start Fresh** only when you intentionally want a permanent zero-data reset.

**Data safety**
- On first launch, existing rows from the starter workbook are imported into the local database once. The original workbook is not edited or deleted.
- Photos and the database stay in this project folder. Backups are ZIP files saved under `backups` and can also be downloaded.
- The app does not create a backup while the computer is switched off. Create one before major edits.
- AI reading sends the photo to Google Gemini. Do not upload confidential plant records unless your organisation permits it.
- Deleting an activity or pending-job row does not delete its original archived photo. Deleting an archived photo also deletes all approved rows linked to that photo.
- Column selection changes only the downloaded Excel export. The Excel page also lets you clear a selected field across all records. The full reset permanently removes records, photos, backups, and (optionally) the starter workbook while keeping the app and .env file.
''')
