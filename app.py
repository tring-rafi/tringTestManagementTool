"""
TestForge Pro - Complete test management tool
Per-project passwords | PDF reports with charts | Folder-aware import | Move between folders
"""
import csv, hashlib, io, json, os, re, shutil, uuid, secrets, smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart

# Google OAuth token verification (installed at startup if missing)
try:
    from google.oauth2 import id_token
    from google.auth.transport import requests as grequests
    GOOGLE_AUTH_OK = True
except ImportError:
    GOOGLE_AUTH_OK = False
    import subprocess, sys
    try:
        subprocess.check_call([sys.executable,"-m","pip","install",
                               "google-auth","google-auth-oauthlib",
                               "--break-system-packages","-q"])
        from google.oauth2 import id_token
        from google.auth.transport import requests as grequests
        GOOGLE_AUTH_OK = True
    except Exception:
        GOOGLE_AUTH_OK = False
from datetime import datetime
from pathlib import Path
from functools import wraps

import anthropic, openpyxl, requests
from flask import Flask, jsonify, request, send_file, Response, session
from flask_cors import CORS
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

def _ensure_reportlab():
    try:
        import reportlab
        return True
    except ImportError:
        import subprocess, sys
        subprocess.check_call([sys.executable, "-m", "pip", "install", "reportlab", "-q"])
        return True

PDF_OK = _ensure_reportlab()

from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle,
                                 Paragraph, Spacer, HRFlowable)
from reportlab.graphics.shapes import Drawing
from reportlab.graphics.charts.piecharts import Pie
from reportlab.graphics.charts.barcharts import VerticalBarChart

app = Flask(__name__)
CORS(app, supports_credentials=True)

DATA_DIR = Path("data")
DATA_DIR.mkdir(exist_ok=True)

# Persistent secret key — survives server restarts so sessions stay valid
_KEY_FILE = DATA_DIR / ".secret_key"
if _KEY_FILE.exists():
    app.secret_key = _KEY_FILE.read_text().strip()
else:
    _new_key = secrets.token_hex(32)
    DATA_DIR.mkdir(exist_ok=True)
    _KEY_FILE.write_text(_new_key)
    app.secret_key = _new_key
USERS_FILE  = DATA_DIR / "_users.json"
CONFIG_FILE  = DATA_DIR / "_config.json"

# Google OAuth Client ID — set this in Settings or as env var
def get_google_client_id():
    return os.environ.get("GOOGLE_CLIENT_ID","") or load_config().get("google_client_id","")
INVITES_FILE = DATA_DIR / "_invites.json"

def load_config():
    if not CONFIG_FILE.exists(): return {}
    try: return json.loads(CONFIG_FILE.read_text())
    except: return {}

def save_config(d):
    CONFIG_FILE.write_text(json.dumps(d, indent=2))

def load_invites():
    if not INVITES_FILE.exists(): return {}
    try: return json.loads(INVITES_FILE.read_text())
    except: return {}

def save_invites(d): INVITES_FILE.write_text(json.dumps(d, indent=2))

def send_invite_email(to_email, inviter_name, token, project_name, base_url):
    """Send invite email via configured SMTP. Returns (ok, error_msg)."""
    cfg = load_config()
    smtp_host = cfg.get("smtp_host","")
    smtp_port = int(cfg.get("smtp_port", 587))
    smtp_user = cfg.get("smtp_user","")
    smtp_pass = cfg.get("smtp_pass","")
    smtp_from = cfg.get("smtp_from", smtp_user)

    if not smtp_host or not smtp_user:
        return False, "SMTP not configured. Go to Settings → Email to set up."

    invite_url = f"{base_url}/accept-invite?token={token}"

    html_body = f"""
    <div style="font-family:Arial,sans-serif;max-width:520px;margin:0 auto;padding:24px">
      <div style="background:#2563EB;padding:20px;border-radius:10px 10px 0 0;text-align:center">
        <h2 style="color:#fff;margin:0;font-size:1.3rem">🧪 Tring Tests — Invite</h2>
      </div>
      <div style="background:#fff;border:1px solid #e2e8f0;border-top:none;border-radius:0 0 10px 10px;padding:28px">
        <p style="color:#1a2535;font-size:.95rem">Hi there,</p>
        <p style="color:#374b63;font-size:.9rem">
          <strong>{inviter_name}</strong> has invited you to join
          <strong>{project_name or 'Tring Tests'}</strong> as a team member.
        </p>
        <div style="text-align:center;margin:24px 0">
          <a href="{invite_url}"
             style="background:#2563EB;color:#fff;padding:12px 28px;border-radius:8px;
                    text-decoration:none;font-weight:600;font-size:.9rem;display:inline-block">
            Accept Invitation
          </a>
        </div>
        <p style="color:#7a8fa6;font-size:.78rem;text-align:center">
          This invite link expires in 7 days.<br>
          If you didn't expect this, you can safely ignore it.
        </p>
      </div>
    </div>"""

    msg = MIMEMultipart("alternative")
    msg["Subject"] = f"You're invited to join {project_name or 'Tring Tests'}"
    msg["From"]    = smtp_from
    msg["To"]      = to_email
    msg.attach(MIMEText(html_body, "html"))

    try:
        with smtplib.SMTP(smtp_host, smtp_port, timeout=10) as s:
            s.ehlo(); s.starttls(); s.ehlo()
            s.login(smtp_user, smtp_pass)
            s.sendmail(smtp_from, [to_email], msg.as_string())
        return True, ""
    except Exception as e:
        return False, str(e)

def get_shared_api_key():
    """Return the server-configured Anthropic API key, or None if not set."""
    return load_config().get("anthropic_api_key", "")

# ─────────────────────────────────────────────────────────────────────────────
#  HELPERS
# ─────────────────────────────────────────────────────────────────────────────
def hp(pw):   return hashlib.sha256(pw.encode()).hexdigest()

# ─── USER STORE ────────────────────────────────────────────────────────────────
def load_users():
    if not USERS_FILE.exists(): return {}
    return json.loads(USERS_FILE.read_text())

def save_users(users):
    USERS_FILE.parent.mkdir(parents=True, exist_ok=True)
    USERS_FILE.write_text(json.dumps(users, indent=2))

def cur_user():
    """Return the logged-in user dict from session, or None."""
    uid = session.get("uid")
    if not uid: return None
    return load_users().get(uid)

def login_required(f):
    from functools import wraps
    @wraps(f)
    def wrapped(*args, **kwargs):
        if not cur_user():
            return jsonify({"error":"Login required", "login_required":True}), 401
        return f(*args, **kwargs)
    return wrapped
def lj(p, d=None):
    try: return json.loads(Path(p).read_text())
    except: return d
def sj(p, d):
    Path(p).parent.mkdir(parents=True, exist_ok=True)
    Path(p).write_text(json.dumps(d, indent=2, default=str))

def pp(pid):      return DATA_DIR / pid
def pm(pid):      return pp(pid) / "project.json"
def tcd(pid):     return pp(pid) / "testcases"
def rund(pid):    return pp(pid) / "runs"
def tmpf(pid):    return pp(pid) / "template.json"
def folf(pid):    return pp(pid) / "folders.json"
def tcp(pid,tid): return tcd(pid) / f"{tid}.json"
def rp(pid,rid):  return rund(pid) / f"{rid}.json"

def lp(pid):    return lj(pm(pid))
def sp(pid, d): sj(pm(pid), d)
def lt(pid):
    """Load project template — always returns clean, deduplicated fields in-memory."""
    t = lj(tmpf(pid))
    if not t:
        return {"fields": list(DEFAULT_FIELDS)}
    return {"fields": _clean_fields(t.get("fields", []))}

def _clean_fields(saved):
    """Deduplicate and fix fields list. Returns clean list. Does NOT write to disk."""
    default_map = {f["key"]: f for f in DEFAULT_FIELDS}

    KEY_REMAP = {
        "test_scenario":     "title",
        "user_story_number": "notes",
        "feature":           "section",
        "sub_module":        "sub_feature",
        "testing_type":      "category",
    }

    # Pass 1: remap old keys; drop old key if canonical already present
    canonical_present = {f["key"] for f in saved}
    step1 = []
    for sf in saved:
        sf = dict(sf)
        new_key = KEY_REMAP.get(sf["key"])
        if new_key:
            if new_key in canonical_present:
                continue          # canonical exists → drop this duplicate
            sf["key"] = new_key   # rename old → canonical
            canonical_present.add(new_key)
            df = default_map.get(new_key)
            if df:
                sf["label"] = df["label"]
                sf["type"]  = df["type"]
                if df.get("options"): sf["options"] = df["options"]
        step1.append(sf)

    # Pass 2: deduplicate by key (keep first)
    seen, step2 = set(), []
    for sf in step1:
        if sf["key"] not in seen:
            seen.add(sf["key"])
            step2.append(sf)

    # Pass 3: fix label / type / options from DEFAULT_FIELDS
    for sf in step2:
        df = default_map.get(sf["key"])
        if not df: continue
        sf["label"] = df["label"]
        if df.get("type"):    sf["type"] = df["type"]
        if df.get("options"): sf["options"] = df["options"]

    # Pass 4: add missing DEFAULT fields before "notes"
    present = {f["key"] for f in step2}
    for df in DEFAULT_FIELDS:
        if df["key"] not in present:
            notes_idx = next((i for i,f in enumerate(step2) if f["key"]=="notes"), len(step2))
            step2.insert(notes_idx, dict(df))

    return step2
def st(pid, t): sj(tmpf(pid), t)

def lfolders(pid):
    d = lj(folf(pid))
    if not d:
        d = [{"id":"master","name":"Master Suite","color":"#4F9CF9","type":"master",
              "parent_id":"","created_at":datetime.now().isoformat()}]
        sj(folf(pid), d)
    # Ensure every folder has parent_id field (migration for old data)
    changed = False
    for f in d:
        if "parent_id" not in f:
            f["parent_id"] = ""
            changed = True
    if changed:
        sj(folf(pid), d)
    return d
def sfolders(pid, d): sj(folf(pid), d)

def all_projects():
    out = []
    for d in sorted(DATA_DIR.iterdir()):
        if d.is_dir() and (d/"project.json").exists():
            p = lj(d/"project.json")
            if p: out.append(p)
    return out

def all_tcs(pid):
    d = tcd(pid)
    if not d.exists(): return []
    tcs = [lj(f) for f in sorted(d.glob("*.json"))]
    return sorted([t for t in tcs if t], key=lambda x: x.get("created_at",""))

def all_runs(pid):
    d = rund(pid)
    if not d.exists(): return []
    rs = [lj(f) for f in sorted(d.glob("*.json"))]
    return sorted([r for r in rs if r], key=lambda x: x.get("created_at",""), reverse=True)

def next_tcid(pid):
    nums = [int(m.group()) for tc in all_tcs(pid)
            for m in [re.search(r"\d+", tc.get("test_case_id",""))] if m]
    return f"TC-{(max(nums)+1 if nums else 1):03d}"

def comp_sum(tcs):
    c = {"Pass":0,"Fail":0,"Blocked":0,"Skipped":0,"Not Executed":0}
    for tc in tcs: s=tc.get("status","Not Executed"); c[s]=c.get(s,0)+1
    total=len(tcs); pct={k:round(v/total*100,1) if total else 0 for k,v in c.items()}
    ex=total-c.get("Not Executed",0)
    return {"counts":c,"pct":pct,"total":total,"executed":ex,
            "pass_rate":round(c.get("Pass",0)/ex*100,1) if ex else 0}

# ─────────────────────────────────────────────────────────────────────────────
#  PER-PROJECT AUTH  (unlocked list stored per logged-in user, not in session)
# ─────────────────────────────────────────────────────────────────────────────
def get_unlocked():
    """Return set of project IDs unlocked by the CURRENT logged-in user."""
    u = cur_user()
    if not u: return set()
    return set(u.get("unlocked_projects", []))

def unlock(pid):
    """Record that the current user has unlocked this project."""
    u = cur_user()
    if not u: return
    users = load_users()
    uid = u["id"]
    if uid not in users: return
    existing = set(users[uid].get("unlocked_projects", []))
    existing.add(pid)
    users[uid]["unlocked_projects"] = list(existing)
    save_users(users)

def is_unlocked(pid):
    return pid in get_unlocked()

def clear_user_unlocks(uid):
    """Remove all unlocked projects for this user (called on logout)."""
    users = load_users()
    if uid in users:
        users[uid]["unlocked_projects"] = []
        save_users(users)

def proj_auth(f):
    @wraps(f)
    def wrapped(*args, **kwargs):
        pid = kwargs.get("pid")
        if pid:
            u = cur_user()
            if not u:
                return jsonify({"error":"Login required"}), 401
            p = lp(pid)
            if not p:
                return jsonify({"error":"Project not found"}), 404
            # Admin can access all projects
            # Members can only access projects they are in allowed_users
            if u.get("role") != "admin":
                allowed = p.get("allowed_users", [])
                if u["id"] not in allowed:
                    return jsonify({"error":"Access denied"}), 403
        return f(*args, **kwargs)
    return wrapped

# ─────────────────────────────────────────────────────────────────────────────
#  DEFAULT TEMPLATE
# ─────────────────────────────────────────────────────────────────────────────
DEFAULT_FIELDS = [
    {"key":"test_case_id",   "label":"Test Case ID",             "type":"text",     "width":13,"required":True},
    {"key":"title",          "label":"Test Scenario",             "type":"text",     "width":40,"required":True},
    {"key":"section",        "label":"Feature",                   "type":"text",     "width":20,"required":False},
    {"key":"sub_feature",    "label":"Sub Feature",               "type":"text",     "width":20,"required":False},
    {"key":"sprint",         "label":"Sprint",                    "type":"text",     "width":16,"required":False},
    {"key":"priority",       "label":"Priority",                  "type":"select",   "width":12,"required":True,
     "options":["Critical","High","Medium","Low"]},
    {"key":"category",       "label":"Category",                  "type":"select",   "width":16,"required":False,
     "options":["Regression","Sanity","Smoke","Integration","UAT","Performance"]},
    {"key":"test_type",      "label":"Type",                      "type":"select",   "width":16,"required":False,
     "options":["Positive","Negative","EdgeCase","Functional","Integration"]},
    {"key":"device",         "label":"Device",                    "type":"text",     "width":14,"required":False},
    {"key":"description",    "label":"Test Case Description",     "type":"textarea", "width":40,"required":False},
    {"key":"preconditions",  "label":"Pre-conditions",            "type":"textarea", "width":30,"required":False},
    {"key":"test_steps",     "label":"Test Steps",                "type":"textarea", "width":50,"required":True},
    {"key":"expected_result","label":"Expected Result",           "type":"textarea", "width":45,"required":True},
    {"key":"actual_result",  "label":"Actual Result",             "type":"textarea", "width":35,"required":False},
    {"key":"status",         "label":"Status",                    "type":"select",   "width":14,"required":False,
     "options":["Not Executed","Pass","Fail","Blocked","Skipped"]},
    {"key":"notes",          "label":"Notes",                     "type":"textarea", "width":28,"required":False},
    {"key":"assigned_to",    "label":"Assigned To",               "type":"text",     "width":18,"required":False},
]

# ─────────────────────────────────────────────────────────────────────────────
#  EXCEL EXPORT
# ─────────────────────────────────────────────────────────────────────────────
_BH="0F172A"; _FH="F8FAFC"; _BT="1E3A5F"; _FT="BFDBFE"; _AC="3B82F6"
_RA="F0F7FF"; _BO="CBD5E1"
_PRI={"Critical":("FEF2F2","EF4444"),"High":("FFFBEB","F59E0B"),
      "Medium":("EFF6FF","3B82F6"),"Low":("F0FDF4","22C55E")}
_STA={"Pass":("F0FDF4","16A34A"),"Fail":("FEF2F2","DC2626"),
      "Blocked":("FFF7ED","EA580C"),"Skipped":("F5F3FF","7C3AED"),
      "Not Executed":("F8FAFC","94A3B8")}
def _b(c=_BO): s=Side(style="thin",color=c); return Border(left=s,right=s,top=s,bottom=s)
def _f(h): return PatternFill("solid",fgColor=h)

def to_xlsx(tcs, fields, pname, title="Test Cases"):
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Summary"
    ws.merge_cells("A1:E1"); c=ws["A1"]
    c.value=f"TestForge Pro — {pname}"; c.fill=_f(_BT)
    c.font=Font(name="Calibri",bold=True,size=16,color=_FT)
    c.alignment=Alignment(horizontal="center",vertical="center"); ws.row_dimensions[1].height=36
    for r,(k,v) in enumerate([("Project",pname),("Report",title),("Total",str(len(tcs))),
                                ("Generated",datetime.now().strftime("%Y-%m-%d %H:%M"))],3):
        ws.cell(r,1,k).font=Font(name="Calibri",bold=True,size=10,color="475569")
        ws.cell(r,2,v).font=Font(name="Calibri",size=10)
    sta={}
    for tc in tcs: s=tc.get("status","Not Executed"); sta[s]=sta.get(s,0)+1
    ws.cell(10,1,"Status Breakdown").font=Font(name="Calibri",bold=True,size=10,color="475569")
    for off,(s,n) in enumerate(sta.items()):
        bg,fg=_STA.get(s,("F8FAFC","475569")); row=11+off
        lc=ws.cell(row,1,s); cc=ws.cell(row,2,n)
        lc.fill=_f(bg); lc.font=Font(name="Calibri",bold=True,color=fg,size=10)
        cc.font=Font(name="Calibri",size=10,bold=True); lc.border=cc.border=_b()
        pct=round(n/len(tcs)*100,1) if tcs else 0
        bc=ws.cell(row,3,f"{pct}%  "+"█"*int(pct//5))
        bc.font=Font(name="Calibri",size=10,color=fg); bc.border=_b()
    ws.column_dimensions["A"].width=20; ws.column_dimensions["B"].width=10
    ws.column_dimensions["C"].width=30
    ws2=wb.create_sheet("Test Cases"); nc=len(fields)
    ws2.merge_cells(f"A1:{get_column_letter(nc)}1")
    h=ws2["A1"]; h.value=f"{title}  ·  {pname}"; h.fill=_f(_BT)
    h.font=Font(name="Calibri",bold=True,size=13,color=_FT)
    h.alignment=Alignment(horizontal="left",vertical="center",indent=2)
    ws2.row_dimensions[1].height=30; HR=3; ws2.row_dimensions[HR].height=28
    keys=[f["key"] for f in fields]
    for col,field in enumerate(fields,1):
        c=ws2.cell(HR,col,field["label"])
        c.font=Font(name="Calibri",bold=True,size=10,color=_FH); c.fill=_f(_BH)
        c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
        c.border=_b("334155"); ws2.column_dimensions[get_column_letter(col)].width=field.get("width",20)
    ws2.freeze_panes=f"A{HR+1}"
    for r,tc in enumerate(tcs,1):
        er=HR+r; ws2.row_dimensions[er].height=55
        for col,key in enumerate(keys,1):
            val=tc.get(key,""); c=ws2.cell(er,col,val)
            c.font=Font(name="Calibri",size=9)
            c.alignment=Alignment(vertical="top",wrap_text=True); c.border=_b()
            if r%2==0: c.fill=_f(_RA)
            if key=="priority" and val in _PRI:
                bg,fg=_PRI[val]; c.fill=_f(bg)
                c.font=Font(name="Calibri",size=9,bold=True,color=fg)
                c.alignment=Alignment(horizontal="center",vertical="center")
            if key=="status" and val in _STA:
                bg,fg=_STA[val]; c.fill=_f(bg)
                c.font=Font(name="Calibri",size=9,bold=True,color=fg)
                c.alignment=Alignment(horizontal="center",vertical="center")
            if key=="test_case_id":
                c.font=Font(name="Calibri",size=9,bold=True,color=_AC)
                c.alignment=Alignment(horizontal="center",vertical="center")
    ws2.auto_filter.ref=f"A{HR}:{get_column_letter(nc)}{HR+len(tcs)}"
    wb.active=ws2; return wb

# ─────────────────────────────────────────────────────────────────────────────
#  PDF REPORT WITH CHARTS
# ─────────────────────────────────────────────────────────────────────────────
def to_pdf(tcs, pname, run_name="", summary=None):
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4,
                            rightMargin=1.5*cm, leftMargin=1.5*cm,
                            topMargin=2*cm, bottomMargin=2*cm)
    sty = getSampleStyleSheet(); story = []
    TS = ParagraphStyle("T", parent=sty["Title"], fontSize=20,
                        textColor=colors.HexColor("#1E3A5F"), spaceAfter=4)
    SS = ParagraphStyle("S", parent=sty["Normal"], fontSize=10,
                        textColor=colors.HexColor("#64748B"), spaceAfter=18)
    HS = ParagraphStyle("H", parent=sty["Normal"], fontSize=12,
                        textColor=colors.HexColor("#1E3A5F"), fontName="Helvetica-Bold",
                        spaceBefore=14, spaceAfter=8)

    # ── Header: Tring Tests branding ───────────────────────────────────────
    story.append(Paragraph("Tringhub Tests Management Tool — Test Report", TS))
    story.append(Paragraph(
        f"{pname}  •  {run_name or 'All Test Cases'}  •  "
        f"{datetime.now().strftime('%Y-%m-%d %H:%M')}", SS))
    story.append(HRFlowable(width="100%", thickness=2,
                             color=colors.HexColor("#2563EB"), spaceAfter=18))

    # ── Summary table + Pie chart ──────────────────────────────────────────
    if not summary: summary = comp_sum(tcs)
    counts = summary.get("counts", {}); total = summary.get("total", len(tcs))
    pr = summary.get("pass_rate", 0)

    STA_COL = {"Pass":"#22C55E","Fail":"#EF4444","Blocked":"#F59E0B",
               "Skipped":"#A78BFA","Not Executed":"#94A3B8"}
    stat_rows = [["Status","Count","Percentage"]]
    for k,v in counts.items():
        pct = round(v/total*100, 1) if total else 0
        stat_rows.append([k, str(v), f"{pct}%"])
    stat_rows.append(["Pass Rate", f"{pr}%", ""])
    stat_rows.append(["Total Cases", str(total), ""])

    stat_tbl = Table(stat_rows, colWidths=[4.5*cm, 2.5*cm, 3*cm])
    stat_tbl.setStyle(TableStyle([
        ("BACKGROUND",(0,0),(-1,0), colors.HexColor("#1E293B")),
        ("TEXTCOLOR",  (0,0),(-1,0), colors.white),
        ("FONTNAME",   (0,0),(-1,0), "Helvetica-Bold"),
        ("FONTSIZE",   (0,0),(-1,-1), 9),
        ("ROWBACKGROUNDS",(0,1),(-1,-1),
         [colors.HexColor("#F8FAFC"), colors.HexColor("#EFF6FF")]),
        ("GRID",(0,0),(-1,-1), 0.5, colors.HexColor("#CBD5E1")),
        ("PADDING",(0,0),(-1,-1), 6),
        ("FONTNAME",(0,len(counts)+1),(-1,-1),"Helvetica-Bold"),
        ("TEXTCOLOR",(0,len(counts)+1),(1,len(counts)+1),colors.HexColor("#2563EB")),
    ]))

    # ── Pie chart with percentage labels ───────────────────────────────────
    pie_data = [(k,v) for k,v in counts.items() if v > 0]
    pie_drawing = Drawing(200, 180)
    pie = Pie()
    pie.x = 25; pie.y = 20; pie.width = 150; pie.height = 150
    pie.data = [p[1] for p in pie_data]
    pie.labels = [
        f"{p[0]} {round(p[1]/total*100,1) if total else 0}%"
        for p in pie_data
    ]
    pie.sideLabels = 1
    pie.sideLabelsOffset = 0.12
    for i,(k,_) in enumerate(pie_data):
        pie.slices[i].fillColor   = colors.HexColor(STA_COL.get(k,"#94A3B8"))
        pie.slices[i].strokeColor = colors.white
        pie.slices[i].strokeWidth = 2
    pie.slices.fontSize = 7.5
    pie.slices.fontName = "Helvetica-Bold"
    pie_drawing.add(pie)

    summary_layout = Table([[stat_tbl, pie_drawing]], colWidths=[11*cm, 8.5*cm])
    summary_layout.setStyle(TableStyle([
        ("VALIGN",(0,0),(-1,-1),"MIDDLE"),
        ("LEFTPADDING",(0,0),(-1,-1), 0),
        ("RIGHTPADDING",(0,0),(-1,-1), 0),
    ]))
    story.append(summary_layout)

    # ── Priority bar chart ─────────────────────────────────────────────────
    pri = {}
    for tc in tcs: p=tc.get("priority","Unknown"); pri[p]=pri.get(p,0)+1
    if pri:
        story.append(Paragraph("Priority Breakdown", HS))
        PRI_COL = {"Critical":"#EF4444","High":"#F59E0B",
                   "Medium":"#3B82F6","Low":"#22C55E"}
        bar_d = Drawing(450, 120)
        bc = VerticalBarChart()
        bc.x=40; bc.y=15; bc.height=95; bc.width=400
        pri_k = list(pri.keys()); pri_v = list(pri.values())
        bc.data = [pri_v]
        bc.categoryAxis.categoryNames = pri_k
        bc.categoryAxis.labels.fontSize = 9
        bc.categoryAxis.labels.fontName = "Helvetica-Bold"
        bc.valueAxis.valueMin = 0
        bc.valueAxis.valueMax = max(pri_v)+1 if pri_v else 5
        bc.valueAxis.valueStep = 1
        bc.valueAxis.labels.fontSize = 8
        bc.barWidth = 28
        for i,k in enumerate(pri_k):
            bc.bars[(0,i)].fillColor = colors.HexColor(PRI_COL.get(k,"#3B82F6"))
        bar_d.add(bc); story.append(bar_d)

    # ── Test cases table with proper word-wrap ─────────────────────────────
    story.append(Spacer(1, 12))
    story.append(HRFlowable(width="100%", thickness=1,
                             color=colors.HexColor("#E2E8F0"), spaceAfter=10))
    story.append(Paragraph("Test Case Details", HS))

    STA_BG = {"Pass":    colors.HexColor("#F0FDF4"),
              "Fail":    colors.HexColor("#FEF2F2"),
              "Blocked": colors.HexColor("#FFFBEB"),
              "Skipped": colors.HexColor("#F5F3FF"),
              "Not Executed": colors.HexColor("#F8FAFC")}
    STA_TXT = {"Pass":"#15803D","Fail":"#DC2626","Blocked":"#D97706",
               "Skipped":"#7C3AED","Not Executed":"#64748B"}
    PRI_TXT = {"Critical":"#DC2626","High":"#D97706","Medium":"#2563EB","Low":"#15803D"}

    def pc(text, bold=False, col="#1E293B", sz=7):
        return Paragraph(str(text or ""),
                         ParagraphStyle("c"+str(id(text)),
                                        fontName="Helvetica-Bold" if bold else "Helvetica",
                                        fontSize=sz, textColor=colors.HexColor(col),
                                        leading=10))

    # Column widths sum = ~18cm (A4 portrait usable width)
    col_w = [2.0*cm, 5.0*cm, 1.8*cm, 2.0*cm, 3.8*cm, 3.4*cm]

    hdr_row = [pc("ID",True,"#FFF",8), pc("Test Scenario",True,"#FFF",8),
               pc("Priority",True,"#FFF",8), pc("Status",True,"#FFF",8),
               pc("Test Steps",True,"#FFF",8), pc("Expected Result",True,"#FFF",8)]
    tc_rows = [hdr_row]
    row_bgs = [colors.HexColor("#1E293B")]

    for tc in tcs:
        sta   = tc.get("status","Not Executed")
        steps = tc.get("test_steps","") or ""
        exp   = tc.get("expected_result","") or ""
        pri   = tc.get("priority","")
        tc_rows.append([
            pc(tc.get("test_case_id",""), bold=True, col="#2563EB"),
            pc(tc.get("title","") or tc.get("test_scenario","")),
            pc(pri, bold=True, col=PRI_TXT.get(pri,"#1E293B")),
            pc(sta, bold=True, col=STA_TXT.get(sta,"#64748B")),
            pc(steps[:220] + ("..." if len(steps)>220 else "")),
            pc(exp[:160]   + ("..." if len(exp)>160 else "")),
        ])
        row_bgs.append(STA_BG.get(sta, colors.HexColor("#F8FAFC")))

    tc_tbl = Table(tc_rows, colWidths=col_w, repeatRows=1)
    ts_list = [
        ("BACKGROUND",(0,0),(-1,0), colors.HexColor("#1E293B")),
        ("GRID",       (0,0),(-1,-1), 0.3, colors.HexColor("#CBD5E1")),
        ("VALIGN",     (0,0),(-1,-1), "TOP"),
        ("TOPPADDING", (0,0),(-1,-1), 5),
        ("BOTTOMPADDING",(0,0),(-1,-1), 5),
        ("LEFTPADDING",(0,0),(-1,-1), 5),
        ("RIGHTPADDING",(0,0),(-1,-1), 5),
    ]
    for i,bg in enumerate(row_bgs[1:],1):
        ts_list.append(("BACKGROUND",(0,i),(-1,i), bg))
    tc_tbl.setStyle(TableStyle(ts_list))
    story.append(tc_tbl)

    # ── Footer ─────────────────────────────────────────────────────────────
    story.append(Spacer(1,18))
    FS = ParagraphStyle("F", parent=sty["Normal"], fontSize=8,
                        textColor=colors.HexColor("#94A3B8"), alignment=1)
    story.append(Paragraph(
        f"Generated by Tringhub Tests Management Tool  •  "
        f"{datetime.now().strftime('%Y-%m-%d %H:%M')}  •  {len(tcs)} test cases", FS))
    doc.build(story); buf.seek(0); return buf
# ─────────────────────────────────────────────────────────────────────────────
#  IMPORT HELPERS
# ─────────────────────────────────────────────────────────────────────────────
def imp_xlsx(data, fields):
    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    # Pick best sheet: prefer one with "test" or "case" in name
    ws = next((wb[n] for n in wb.sheetnames
               if "test" in n.lower() or "case" in n.lower()), wb.active)
    # Find header row (first row with 3+ non-empty string cells)
    hr = None
    for row in ws.iter_rows(max_row=15):
        non_empty = [c for c in row if c.value and str(c.value).strip()]
        if len(non_empty) >= 3:
            hr = row[0].row; break
    if not hr: return []
    # Get headers from header row
    header_row = list(ws.iter_rows(min_row=hr, max_row=hr, values_only=False))[0]
    headers = [str(c.value).strip() if c.value else "" for c in header_row]
    col_map = _build_col_map(headers, fields)  # key=col_index, val=field_key
    idx_map = {i: col_map[h] for i,h in enumerate(headers) if h in col_map}
    tcs = []
    for row in ws.iter_rows(min_row=hr+1, values_only=True):
        if not any(v for v in row if v is not None and str(v).strip()): continue
        tc = {"id":uuid.uuid4().hex[:10],
              "created_at":datetime.now().isoformat(),
              "updated_at":datetime.now().isoformat(),
              "status":"Not Executed","actual_result":""}
        for ci, key in idx_map.items():
            val = row[ci] if ci < len(row) else None
            val = str(val).strip() if val is not None else ""
            if not val: continue
            if key == "priority":
                val = PRIORITY_MAP.get(val.lower().strip(), val.title())
            elif key == "test_type":
                val = TYPE_MAP.get(val.lower().strip(), val)
            elif key == "category":
                val = CATEGORY_MAP.get(val.lower().strip(), val)
            elif key == "status":
                val = STATUS_NORM.get(val.lower().strip(), val or "Not Executed")
            tc[key] = val
        if tc.get("title") or tc.get("test_case_id"):
            tcs.append(tc)
    return tcs

def _build_col_map(headers, fields):
    """Smart column mapper with priority ordering.
    When multiple columns could map to the same field, the highest-priority one wins.
    Priority: exact key match > primary label > alternate label.
    """
    # Ordered list: (csv_column_pattern, our_field_key, priority)
    # Lower priority number = higher priority (wins over higher numbers)
    MAPPINGS = [
        # ── Test Case ID ──────────────────────────────────────────────────
        ("test_case_id",       "test_case_id", 1),
        ("test case id",       "test_case_id", 1),
        ("testcase id",        "test_case_id", 1),
        ("testcaseid",         "test_case_id", 1),
        ("tc id",              "test_case_id", 2),
        ("tcid",               "test_case_id", 2),
        ("case id",            "test_case_id", 2),
        ("id",                 "test_case_id", 9),  # low priority — only if nothing else matches
        # ── Title (Test Scenario wins over description) ───────────────────
        ("title",              "title", 1),
        ("test scenario",      "title", 1),
        ("scenario",           "title", 2),
        ("test name",          "title", 2),
        ("name",               "title", 3),
        ("summary",            "title", 3),
        ("test summary",       "title", 3),
        ("test case",          "title", 4),
        ("test case description", "description", 1),  # dedicated description field
        ("test description",   "description", 2),
        ("tc description",     "description", 3),
        ("description",        "description", 4),    # generic description → description field
        # ── Section / Feature ─────────────────────────────────────────────
        ("section",            "section", 1),
        ("feature",            "section", 1),
        ("feature/ module",    "section", 1),
        ("feature/module",     "section", 1),
        ("feature / module",   "section", 1),
        ("module",             "section", 2),
        ("area",               "section", 3),
        ("sub feature",        "sub_feature", 1),
        ("sub-feature",        "sub_feature", 1),
        ("sub_feature",        "sub_feature", 1),
        ("sub-module",         "sub_feature", 1),
        ("sub module",         "sub_feature", 1),
        ("submodule",          "sub_feature", 1),
        ("sub_module",         "sub_feature", 1),
        # ── Sprint ───────────────────────────────────────────────────────────
        ("sprint",             "sprint",      1),
        ("sprint name",        "sprint",      1),
        ("sprint_name",        "sprint",      1),
        ("iteration",          "sprint",      2),
        # Testing Type (Regression/Sanity) → category (highest priority)
        ("testing type",       "category",    1),
        ("testing_type",       "category",    1),
        # Category column → category (lower priority, loses to Testing Type)
        ("category",           "category",    3),
        ("test category",      "category",    3),
        ("test_category",      "category",    3),
        # ── Priority ─────────────────────────────────────────────────────
        ("priority",           "priority", 1),
        ("criticality",        "priority", 2),
        ("severity",           "priority", 3),
        # ── Type ─────────────────────────────────────────────────────────
        ("test_type",          "test_type", 1),
        ("type",               "test_type", 1),
        ("test type",          "test_type", 1),
        ("testing type",       "category",  1),
        ("testing_type",       "category",  1),
        # ── Preconditions ────────────────────────────────────────────────
        ("preconditions",      "preconditions", 1),
        ("pre-conditions",     "preconditions", 1),
        ("pre conditions",     "preconditions", 1),
        ("precondition",       "preconditions", 1),
        ("pre-condition",      "preconditions", 1),  # singular variant
        ("pre condition",      "preconditions", 1),  # singular variant no hyphen
        ("prerequisites",      "preconditions", 2),
        # ── Test Steps ───────────────────────────────────────────────────
        ("test_steps",         "test_steps", 1),
        ("test steps",         "test_steps", 1),
        ("step description",   "test_steps", 1),
        ("step_description",   "test_steps", 1),
        ("steps",              "test_steps", 2),
        ("step",               "test_steps", 2),
        ("steps to reproduce", "test_steps", 2),
        ("test procedure",     "test_steps", 2),
        ("procedure",          "test_steps", 3),
        ("action",             "test_steps", 3),
        ("actions",            "test_steps", 3),
        # ── Expected Result ───────────────────────────────────────────────
        ("expected_result",    "expected_result", 1),
        ("expected result",    "expected_result", 1),
        ("expected results",   "expected_result", 1),
        ("expected",           "expected_result", 2),
        ("expected outcome",   "expected_result", 2),
        ("expected behavior",  "expected_result", 2),
        ("expected behaviour", "expected_result", 2),
        # ── Actual Result ────────────────────────────────────────────────
        ("actual_result",      "actual_result", 1),
        ("actual result",      "actual_result", 1),
        ("actual results",     "actual_result", 1),
        ("actual",             "actual_result", 2),
        # ── Status ───────────────────────────────────────────────────────
        ("status",             "status", 1),
        ("result",             "status", 3),
        # ── Notes ────────────────────────────────────────────────────────
        ("notes",                   "notes", 1),
        ("note",                    "notes", 1),
        ("comments",                "notes", 2),
        ("comment",                 "notes", 2),
        ("remarks",                 "notes", 2),
        ("requirement reference",   "notes", 3),
        ("requirement_reference",   "notes", 3),
        ("user story number",       "notes", 3),
        ("user story",              "notes", 4),
        # ── Device / Platform ──────────────────────────────────────────
        ("device",                  "device", 1),
        ("platform",                "device", 1),
        ("os",                      "device", 2),
        # ── Status / Test Status ───────────────────────────────────────
        ("status",                  "status", 1),
        ("test status",             "status", 1),
        ("test_status",             "status", 1),
        # ── Assigned To / Executed By ──────────────────────────────────
        ("assigned_to",             "assigned_to", 1),
        ("assigned to",             "assigned_to", 1),
        ("assignee",                "assigned_to", 2),
        ("tester",                  "assigned_to", 2),
        ("executed by",             "assigned_to", 3),
    ]

    # Also include field label/key mappings from template with lower priority
    field_mappings = []
    for f in fields:
        field_mappings.append((f["label"].lower(), f["key"], 5))
        field_mappings.append((f["key"].lower(),   f["key"], 4))

    all_mappings = MAPPINGS + field_mappings

    # For each header, find best matching rule (lowest priority number wins)
    col_map = {}  # header -> field_key
    # Track best priority found per field_key to avoid duplicate assignments
    field_best = {}  # field_key -> (priority, header)

    for h in (headers or []):
        if h is None: continue
        clean = str(h).strip().lower().replace("\n","").replace("\r","").strip()
        if not clean: continue

        best_priority = 999; best_key = None
        for pattern, field_key, priority in all_mappings:
            if clean == pattern and priority < best_priority:
                best_priority = priority; best_key = field_key

        if best_key:
            # Check if this field already has a better (lower priority) mapping
            existing = field_best.get(best_key)
            if existing is None or best_priority < existing[0]:
                # Remove old mapping if it exists
                if existing:
                    del col_map[existing[1]]
                col_map[h] = best_key
                field_best[best_key] = (best_priority, h)

    return col_map


PRIORITY_MAP = {
    "high": "High", "h": "High", "1": "High",
    "medium": "Medium", "med": "Medium", "m": "Medium", "2": "Medium",
    "low": "Low", "l": "Low", "3": "Low",
    "critical": "Critical", "crit": "Critical", "c": "Critical",
    "p1": "Critical", "p2": "High", "p3": "Medium", "p4": "Low",
}

STATUS_NORM = {
    "passed": "Pass", "pass": "Pass",
    "failed": "Fail", "fail": "Fail",
    "blocked": "Blocked", "skipped": "Skipped",
    "not executed": "Not Executed", "not run": "Not Executed",
    "": "Not Executed",
}
TYPE_MAP = {
    # Keep Positive/Negative/EdgeCase as-is (these are test types in the CSV)
    "positive":    "Positive",
    "negative":    "Negative",
    "edgecase":    "EdgeCase",
    "edge case":   "EdgeCase",
    "functional":  "Functional",
    "integration": "Integration",
}

# Separate map for Category field normalization
CATEGORY_MAP = {
    "regression":  "Regression",
    "sanity":      "Sanity",
    "sanity ":     "Sanity",
    "smoke":       "Smoke",
    "integration": "Integration",
    "uat":         "UAT",
    "performance": "Performance",
}


def imp_csv(text, fields):
    try:
        text = text.encode("latin-1").decode("utf-8-sig")
    except Exception:
        pass

    reader = csv.DictReader(io.StringIO(text))
    col_map = _build_col_map(reader.fieldnames or [], fields)

    # Fallback: for unmapped columns, fill empty target fields
    FALLBACK_MAP = {
        "criticality": "priority", "severity": "priority",
        "testing type": "category", "testing_type": "category",
        "requirement reference": "notes", "requirement_reference": "notes",
        "user story number": "notes",
        "device": "device", "platform": "device",
        "test status": "status", "test_status": "status",
        "executed by": "assigned_to",
        "step description": "test_steps", "step_description": "test_steps",
        "pre-condition": "preconditions", "pre condition": "preconditions",
    }

    tcs = []
    for row in reader:
        if not any(v and v.strip() for v in row.values()):
            continue
        tc = {"id": uuid.uuid4().hex[:10],
              "created_at": datetime.now().isoformat(),
              "updated_at": datetime.now().isoformat(),
              "status": "Not Executed", "actual_result": ""}

        def _store(key, val):
            val = (val or "").strip()
            if not val: return
            if key == "priority":
                val = PRIORITY_MAP.get(val.lower().strip(), val.title())
            elif key == "test_type":
                val = TYPE_MAP.get(val.lower().strip(), val)
            elif key == "category":
                val = CATEGORY_MAP.get(val.lower().strip(), val)
            elif key == "status":
                val = STATUS_NORM.get(val.lower().strip(), val or "Not Executed")
            tc[key] = val

        # Pass 1: direct column map
        for col, key in col_map.items():
            _store(key, row.get(col, ""))

        # Pass 2: fallback map — fills only if target still empty
        for col, val in row.items():
            if not val or not val.strip(): continue
            clean = (col or "").strip().lower()
            fb_key = FALLBACK_MAP.get(clean)
            if fb_key and not tc.get(fb_key):
                _store(fb_key, val)

        if tc.get("title") or tc.get("test_case_id"):
            tcs.append(tc)
    return tcs


# ─────────────────────────────────────────────────────────────────────────────
#  GITHUB + AI
# ─────────────────────────────────────────────────────────────────────────────
def fetch_gh(repo, num, token):
    hdrs = {"Accept":"application/vnd.github+json"}
    if token: hdrs["Authorization"] = f"Bearer {token}"
    r = requests.get(f"https://api.github.com/repos/{repo}/issues/{num}",
                     headers=hdrs, timeout=15)
    r.raise_for_status(); d = r.json(); body = d.get("body") or ""
    def ac(text):
        for pat in [r"(?:#+\s*)?acceptance[_ ]criteria[:\s]*([\s\S]+?)(?=\n#{1,3}\s|\Z)",
                    r"given\b[\s\S]+?then\b[\s\S]+?(?=\n#{1,3}\s|\Z)"]:
            m = re.search(pat, text, re.IGNORECASE)
            if m: return m.group(1 if m.lastindex else 0).strip()
        return text.strip()
    return {"id":str(d["number"]),"title":d["title"],"description":body,
            "acceptance_criteria":ac(body),
            "labels":[l["name"] for l in d.get("labels",[])],
            "url":d["html_url"]}

def gen_ai(story, fields, api_key):
    client = anthropic.Anthropic(api_key=api_key)

    # story can be a dict (GitHub) or plain string (paste AC)
    if isinstance(story, str):
        story_title = ""
        story_desc  = ""
        story_ac    = story
    else:
        story_title = story.get("title", "")
        story_desc  = story.get("description", "")
        story_ac    = story.get("acceptance_criteria", "") or "Derive from the description above."

    # Feature name from title
    import re as _re
    feature_name = _re.sub(r'\[.*?\]', '', story_title).strip()
    if feature_name:
        words = feature_name.split()
        feature_name = " ".join(words[:3]) if len(words) > 1 else words[0]
    else:
        feature_name = "Feature"

    prompt = f"""You are a senior QA engineer generating test cases from acceptance criteria.

STORY TITLE: {story_title}
DESCRIPTION: {story_desc}

ACCEPTANCE CRITERIA:
{story_ac}

YOUR TASK: Generate a COMPLETE set of well-consolidated test cases. Quality over quantity.

CRITICAL CONSOLIDATION RULES - STRICTLY ENFORCED:

1. SAME STATE / SAME BEHAVIOUR = ONE TEST CASE (NOT separate TCs per item)
   BAD: "Verify Assessments locked", "Verify Calendar locked", "Verify Chats locked" (3 TCs)
   GOOD: "Verify all sidebar features are locked when approval is pending" (1 TC)
         steps: Check each item: Assessments, Calendar, Chats, Overview, Promotions
         expected: All listed items locked and inaccessible

2. SAME SCREEN UI ELEMENTS = ONE TEST CASE
   BAD: "Verify header", "Verify subtitle", "Verify icon" (3 TCs)  
   GOOD: "Verify Approval Pending screen displays all UI elements" (1 TC)

3. SAME VALIDATION RULE = ONE TEST CASE
   GOOD: "Verify all required fields show error when empty" covers ALL required fields

4. COMPREHENSIVE STEPS: When checking multiple items, list them all explicitly in steps and expected result.
   Step: "Verify each item shows locked state: Assessments, Calendar, Chats, Overview, Promotion Hub"
   Expected: "Assessments: locked/inaccessible, Calendar: locked/inaccessible, Chats: locked/inaccessible, Overview: locked/inaccessible, Promotion Hub: locked/inaccessible"

MANDATORY COVERAGE:
1. UI Layout: ONE TC per screen
2. State-based restrictions: ONE TC covering ALL locked/restricted items in that state
3. Accessible items: ONE TC for what IS still accessible in restricted state
4. Navigation flows: ONE TC per distinct flow
5. Happy path: Full end-to-end
6. Validations: Grouped by rule

GOAL: 15-25 high-quality consolidated TCs. NO redundant single-item test cases.

OUTPUT FORMAT: Return ONLY a valid JSON array. No markdown, no code fences.
Each object must have: test_case_id, title, section, sub_feature, priority, category, test_type, description, preconditions, test_steps, expected_result, actual_result (empty), status (Not Executed), assigned_to (empty), notes (empty)

RULES:
- title: Group by behaviour NOT by individual item. NEVER one TC per locked menu item.
- test_steps: List ALL items being checked explicitly in the steps
- expected_result: Enumerate all expected outcomes clearly
- preconditions: Specific system state required (e.g. "User account is in Approval Pending state")
- priority: Critical=core flows, High=state restrictions, Medium=UI/layout, Low=edge cases
- category: MUST be exactly one of: Regression | Sanity | Smoke — NO OTHER VALUES ALLOWED. Never use "Functional", "Integration", "UI", etc.
- test_type: MUST be exactly one of: Positive | Negative | EdgeCase — NO OTHER VALUES ALLOWED. Never use "UI Display", "State Management", "Navigation", "Functional", etc.

VERIFY BEFORE OUTPUT:
- No two TCs test the same locked state
- All items locked in same state consolidated into ONE TC
- All UI elements on same screen in ONE TC
- Each TC tests something meaningfully DIFFERENT

Output ONLY the JSON array starting with [ and ending with ]"""

    msg = client.messages.create(
        model="claude-sonnet-4-5",  # Sonnet has higher output capacity for large generations
        max_tokens=16000,
        messages=[{"role": "user", "content": prompt}]
    )

    raw = msg.content[0].text.strip()
    raw = re.sub(r"^```(?:json)?\s*", "", raw)
    raw = re.sub(r"\s*```$", "", raw)
    raw = re.sub(r",\s*([}\]])", r"\1", raw)

    def fix_truncated_json(s):
        """Attempt to fix a truncated JSON array by closing open structures."""
        s = s.strip()
        # Find the last complete object by counting braces
        depth = 0
        last_complete = 0
        in_string = False
        escape_next = False
        for i, ch in enumerate(s):
            if escape_next:
                escape_next = False
                continue
            if ch == '\\' and in_string:
                escape_next = True
                continue
            if ch == '"':
                in_string = not in_string
                continue
            if in_string:
                continue
            if ch == '{':
                depth += 1
            elif ch == '}':
                depth -= 1
                if depth == 0:
                    last_complete = i + 1
        if last_complete > 0:
            truncated = s[:last_complete]
            # Ensure it starts with [ and ends with ]
            if not truncated.startswith('['):
                truncated = '[' + truncated
            truncated = truncated.rstrip(',').rstrip() + ']' 
            return truncated
        return s

    try:
        tcs = json.loads(raw)
    except json.JSONDecodeError:
        # Try to fix truncated JSON
        try:
            fixed = fix_truncated_json(raw)
            tcs = json.loads(fixed)
            print(f"[gen_ai] Recovered {len(tcs)} test cases from truncated JSON")
        except Exception:
            # Last resort: extract any complete JSON array
            match = re.search(r'\[.*\]', raw, re.DOTALL)
            if match:
                try:
                    tcs = json.loads(match.group())
                except Exception:
                    fixed = fix_truncated_json(match.group())
                    tcs = json.loads(fixed)
            else:
                raise

    # Normalize keys
    KEY_ALIASES = {
        "title":"title","test_scenario":"title","scenario":"title","test scenario":"title",
        "test_name":"title","name":"title","test case name":"title","summary":"title",
        "section":"section","feature":"section","module":"section","feature_area":"section",
        "sub_feature":"sub_feature","sub feature":"sub_feature","subfeature":"sub_feature",
        "sub_area":"sub_feature","sub_category":"sub_feature","component":"sub_feature",
        "sprint":"sprint","sprint_name":"sprint","iteration":"sprint",
        "category":"category","test_category":"category","testing_category":"category",
        "priority":"priority","criticality":"priority",
        "test_type":"test_type","type":"test_type","test type":"test_type","case_type":"test_type",
        "preconditions":"preconditions","pre_conditions":"preconditions","pre-conditions":"preconditions",
        "prerequisites":"preconditions","precondition":"preconditions","setup":"preconditions",
        "test_steps":"test_steps","steps":"test_steps","step":"test_steps",
        "test_procedure":"test_steps","procedure":"test_steps","actions":"test_steps",
        "expected_result":"expected_result","expected_results":"expected_result",
        "expected":"expected_result","expected_outcome":"expected_result","expected_output":"expected_result",
        "actual_result":"actual_result","actual":"actual_result",
        "test_case_id":"test_case_id","id":"test_case_id","tc_id":"test_case_id",
        "description":"description","test_description":"description",
        "test case description":"description","tc_description":"description",
        "status":"status","device":"device","platform":"device",
        "notes":"notes","comment":"notes","comments":"notes",
        "assigned_to":"assigned_to","assignee":"assigned_to",
    }

    normalized = []
    for tc in tcs:
        n = {}
        for k, v in tc.items():
            key = k.lower().strip()
            canonical = KEY_ALIASES.get(key.replace(" ", "_")) or KEY_ALIASES.get(key)
            n[canonical if canonical else k] = v
        normalized.append(n)
    tcs = normalized

    # Post-process — fill missing fields and enforce allowed enum values
    VALID_CATEGORIES = {"Regression", "Sanity", "Smoke"}
    VALID_TEST_TYPES = {"Positive", "Negative", "EdgeCase"}

    # Map common AI hallucinations to correct values
    CATEGORY_MAP = {
        "functional": "Regression",
        "integration": "Regression",
        "uat": "Sanity",
        "performance": "Sanity",
        "ui": "Regression",
        "acceptance": "Sanity",
        "end-to-end": "Regression",
        "e2e": "Regression",
        "exploratory": "Regression",
        "system": "Regression",
        "unit": "Regression",
        "validation": "Regression",
    }
    TEST_TYPE_MAP = {
        "edge case": "EdgeCase",
        "edge_case": "EdgeCase",
        "edgecase": "EdgeCase",
        "boundary": "EdgeCase",
        "error": "Negative",
        "error case": "Negative",
        "validation": "Negative",
        "invalid": "Negative",
        "failure": "Negative",
        "exception": "Negative",
        "happy path": "Positive",
        "happy_path": "Positive",
        "success": "Positive",
        "valid": "Positive",
        # Any UI/display/navigation/state types → classify by title keywords
        "ui display": None,  # resolve from title
        "ui behavior": None,
        "ui state": None,
        "state management": None,
        "conditional display": None,
        "data display": None,
        "navigation": "Positive",
        "ui and navigation": "Positive",
        "integration": "Positive",
        "functional": "Positive",
    }

    for i, tc in enumerate(tcs):
        if not tc.get("test_case_id"): tc["test_case_id"] = f"TC-{i+1:03d}"
        t = str(tc.get("title","")).strip()
        if not t or t.lower().startswith("test case") or bool(_re.match(r'^tc[-_]?\d+$', t.lower())):
            tc["title"] = f"Verify {feature_name} - scenario {i+1}"
        if not tc.get("section"):         tc["section"]       = feature_name
        if not tc.get("sub_feature"):     tc["sub_feature"]   = ""
        if not tc.get("priority"):        tc["priority"]      = "Medium"

        # Enforce category: must be Regression, Sanity, or Smoke
        cat = str(tc.get("category", "")).strip()
        if cat not in VALID_CATEGORIES:
            cat_lower = cat.lower()
            tc["category"] = CATEGORY_MAP.get(cat_lower, "Regression")

        # Enforce test_type: must be Positive, Negative, or EdgeCase
        ttype = str(tc.get("test_type", "")).strip()
        if ttype not in VALID_TEST_TYPES:
            ttype_lower = ttype.lower()
            mapped = TEST_TYPE_MAP.get(ttype_lower)
            if mapped is None:
                # Infer from title keywords
                title_lower = tc.get("title","").lower()
                if any(w in title_lower for w in ["invalid","error","fail","not allow","reject","exceed","missing","empty","wrong","restrict","locked","cannot","unable","denied"]):
                    mapped = "Negative"
                elif any(w in title_lower for w in ["boundary","limit","maximum","minimum","exactly","edge","border","overflow"]):
                    mapped = "EdgeCase"
                else:
                    mapped = "Positive"
            tc["test_type"] = mapped if mapped else "Positive"

        if not tc.get("description"):     tc["description"]   = ""
        if not tc.get("preconditions"):   tc["preconditions"] = f"User is on the {feature_name} screen."
        if not tc.get("test_steps"):      tc["test_steps"]    = "1. Execute as described in title."
        if not tc.get("expected_result"): tc["expected_result"] = "System behaves as per acceptance criteria."
        tc.setdefault("actual_result", "")
        tc.setdefault("status", "Not Executed")
        tc.setdefault("assigned_to", "")
        tc.setdefault("notes", "")
    return tcs

# =============================================================================
#  AUTH ROUTES
# =============================================================================

@app.post("/api/auth/signup")
def api_signup():
    b = request.json or {}
    name     = b.get("name","").strip()
    username = b.get("username","").strip().lower()
    password = b.get("password","")
    if not name:
        return jsonify({"error":"Full name is required"}), 400
    if len(name) < 2:
        return jsonify({"error":"Name must be at least 2 characters"}), 400
    if not username:
        return jsonify({"error":"Username is required"}), 400
    if len(username) < 3:
        return jsonify({"error":"Username must be at least 3 characters"}), 400
    if not re.match(r'^[a-z0-9_]+$', username):
        return jsonify({"error":"Username can only contain letters, numbers and underscore"}), 400
    if not password:
        return jsonify({"error":"Password is required"}), 400
    if len(password) < 4:
        return jsonify({"error":"Password must be at least 4 characters"}), 400
    users = load_users()
    if any(u["username"] == username for u in users.values()):
        return jsonify({"error":f'Username "{username}" is already taken. Please choose a different one.'}), 409
    uid = uuid.uuid4().hex[:12]
    # First user becomes admin automatically
    role = "admin" if not users else "member"
    user = {"id":uid, "name":name, "username":username,
            "password":hp(password), "created_at":datetime.now().isoformat(),
            "avatar": name[0].upper(), "role": role}
    users[uid] = user
    save_users(users)
    session["uid"] = uid
    session.permanent = True
    return jsonify({"id":uid, "name":name, "username":username, "avatar":user["avatar"], "role":role})

@app.post("/api/auth/login")
def api_login():
    b = request.json or {}
    username = b.get("username","").strip().lower()
    password = b.get("password","")
    users = load_users()
    user = next((u for u in users.values() if u["username"] == username), None)
    if not username:
        return jsonify({"error":"Username is required"}), 400
    if not password:
        return jsonify({"error":"Password is required"}), 400
    if not user:
        return jsonify({"error":"No account found with that username. Please check or sign up."}), 401
    if user["password"] != hp(password):
        return jsonify({"error":"Incorrect password. Please try again."}), 401
    session["uid"] = user["id"]
    session.permanent = True
    # Ensure role is set — fix if missing
    if "role" not in user:
        users_all = load_users()
        has_admin = any(uu.get("role") == "admin" for uu in users_all.values())
        user["role"] = "admin" if not has_admin else "member"
        users_all[user["id"]]["role"] = user["role"]
        save_users(users_all)
    return jsonify({"id":user["id"], "name":user["name"],
                    "username":user["username"], "avatar":user["avatar"],
                    "role":user.get("role","member"),
                    "email":user.get("email",""),
                    "created_at":user.get("created_at","")})

@app.post("/api/auth/google-userinfo")
def api_google_userinfo():
    """Sign in using Google user info from access token (OAuth2 flow)."""
    b = request.json or {}
    google_id = b.get("sub","")
    email     = b.get("email","").lower().strip()
    name      = b.get("name","") or email.split("@")[0]
    avatar    = name[0].upper() if name else "?"

    if not email:
        return jsonify({"error":"No email from Google"}), 400

    users = load_users()
    uid = None
    for k,u in users.items():
        if u.get("google_id") == google_id or u.get("email","").lower() == email:
            uid = k; break

    if uid:
        users[uid]["google_id"] = google_id
        users[uid]["name"]      = name
        users[uid]["avatar"]    = avatar
        if not users[uid].get("email"): users[uid]["email"] = email
        save_users(users)
    else:
        uid  = uuid.uuid4().hex[:12]
        role = "admin" if not users else "member"
        users[uid] = {"id":uid,"name":name,"username":email.split("@")[0].lower().replace(".","_"),
                      "email":email,"google_id":google_id,"avatar":avatar,"role":role,
                      "created_at":datetime.now().isoformat(),"password":""}
        save_users(users)
        if role == "admin":
            for proj_dir in DATA_DIR.iterdir():
                if not proj_dir.is_dir(): continue
                pfile = proj_dir / "project.json"
                if pfile.exists():
                    try:
                        p = json.loads(pfile.read_text())
                        if uid not in p.get("allowed_users",[]):
                            p.setdefault("allowed_users",[]).append(uid)
                            pfile.write_text(json.dumps(p,indent=2))
                    except: pass

    u = users[uid]
    session["uid"] = uid
    session.permanent = True
    return jsonify({"id":uid,"name":u["name"],"username":u.get("username",""),
                    "avatar":u["avatar"],"email":u.get("email",""),
                    "role":u.get("role","member"),"created_at":u.get("created_at","")})

@app.post("/api/auth/google")
def api_google_auth():
    """Verify Google ID token, create or find user, start session."""
    b = request.json or {}
    credential = b.get("credential","")
    if not credential:
        return jsonify({"error":"No credential provided"}),400

    client_id = get_google_client_id()
    if not client_id:
        return jsonify({"error":"Google Sign-In not configured. Ask admin to set Google Client ID in Settings."}),400

    if not GOOGLE_AUTH_OK:
        return jsonify({"error":"Google auth library not installed. Run: pip install google-auth"}),500

    # Verify token with Google
    try:
        idinfo = id_token.verify_oauth2_token(
            credential, grequests.Request(), client_id, clock_skew_in_seconds=10)
    except Exception as e:
        return jsonify({"error":f"Invalid Google token: {e}"}),401

    google_id = idinfo.get("sub","")
    email     = idinfo.get("email","").lower().strip()
    name      = idinfo.get("name","") or email.split("@")[0]
    avatar    = name[0].upper() if name else "?"

    if not email:
        return jsonify({"error":"Could not get email from Google"}),400

    users = load_users()

    # Find existing user by google_id or email
    uid = None
    for k,u in users.items():
        if u.get("google_id") == google_id or u.get("email","").lower() == email:
            uid = k; break

    if uid:
        # Update google_id and name if changed
        users[uid]["google_id"] = google_id
        users[uid]["name"]      = name
        users[uid]["avatar"]    = avatar
        if not users[uid].get("email"):
            users[uid]["email"] = email
        save_users(users)
    else:
        # New user — create account
        uid = uuid.uuid4().hex[:12]
        # First user becomes admin
        role = "admin" if not users else "member"
        users[uid] = {
            "id":         uid,
            "name":       name,
            "username":   email.split("@")[0].lower().replace(".","_"),
            "email":      email,
            "google_id":  google_id,
            "avatar":     avatar,
            "role":       role,
            "created_at": datetime.now().isoformat(),
            "password":   ""  # no password for Google users
        }
        save_users(users)
        # Grant admin to all projects if first user
        if role == "admin":
            for proj_dir in DATA_DIR.iterdir():
                if not proj_dir.is_dir(): continue
                pfile = proj_dir / "project.json"
                if pfile.exists():
                    try:
                        p = json.loads(pfile.read_text())
                        if uid not in p.get("allowed_users",[]):
                            p.setdefault("allowed_users",[]).append(uid)
                            pfile.write_text(json.dumps(p,indent=2))
                    except: pass

    u = users[uid]
    session["uid"] = uid
    session.permanent = True
    return jsonify({
        "id":         uid,
        "name":       u["name"],
        "username":   u.get("username",""),
        "avatar":     u["avatar"],
        "email":      u.get("email",""),
        "role":       u.get("role","member"),
        "created_at": u.get("created_at","")
    })

@app.post("/api/auth/logout")
def api_logout():
    u = cur_user()
    if u:
        clear_user_unlocks(u["id"])
    session.pop("uid", None)
    return jsonify({"ok":True})

@app.post("/api/auth/auto-login")
def api_auto_login():
    """Auto-login as first admin when Google OAuth is not configured.
    Only works when GOOGLE_CLIENT_ID is not set."""
    cid = get_google_client_id()
    if cid:
        return jsonify({"error": "Auto-login not available when Google is configured"}), 403

    # Already logged in?
    if cur_user():
        return jsonify(cur_user())

    users = load_users()
    # Find the first admin user
    admin = next((u for u in users.values() if u.get("role") == "admin"), None)
    # If no admin exists yet, find any user or create a default one
    if not admin:
        admin = next(iter(users.values()), None) if users else None
    if not admin:
        # Create a default admin user automatically
        uid = "admin_" + uuid.uuid4().hex[:8]
        admin = {
            "id": uid, "username": "admin", "name": "Admin",
            "email": "admin@local", "role": "admin",
            "password": hp("admin"), "created_at": datetime.now().isoformat()
        }
        users[uid] = admin
        save_users(users)
        print(f"[auto-login] Created default admin user: {uid}")

    session["uid"] = admin["id"]
    session.permanent = True
    safe = {k: v for k, v in admin.items() if k != "password"}
    safe.setdefault("role", "admin")
    print(f"[auto-login] Auto-logged in as: {admin.get('name', admin.get('username'))}")
    return jsonify(safe)


@app.put("/api/auth/profile")
@login_required
def api_update_profile():
    """Update own profile — name, email, and personal Anthropic API key."""
    u = cur_user()
    b = request.json or {}
    users = load_users()
    uid = u["id"]

    name = b.get("name","").strip()
    email = b.get("email","").strip().lower()
    api_key = b.get("anthropic_api_key","").strip()

    if name:
        if len(name) < 2:
            return jsonify({"error":"Name must be at least 2 characters"}), 400
        users[uid]["name"] = name
        users[uid]["avatar"] = name[0].upper()

    if email:
        if not re.match(r'^[^@]+@[^@]+[.][^@]+$', email):
            return jsonify({"error":"Invalid email address"}), 400
        if any(v.get("email","") == email and v["id"] != uid for v in users.values()):
            return jsonify({"error":"Email already used by another account"}), 409
        users[uid]["email"] = email

    # Store personal API key (only if provided — empty string clears it)
    if "anthropic_api_key" in b:
        users[uid]["anthropic_api_key"] = api_key

    save_users(users)
    u2 = users[uid]
    ak = u2.get("anthropic_api_key","")
    return jsonify({"ok":True, "name":u2["name"], "email":u2.get("email",""),
                    "avatar":u2["avatar"], "role":u2.get("role","member"),
                    "has_api_key": bool(ak),
                    "api_key_masked": ("sk-ant-..." + ak[-4:]) if len(ak) > 8 else ""})

@app.post("/api/auth/change-password")
@login_required
def api_change_password():
    """Change own password. Requires current password for verification."""
    u = cur_user()
    b = request.json or {}
    current_pw  = b.get("current_password","")
    new_pw      = b.get("new_password","")
    confirm_pw  = b.get("confirm_password","")

    if not current_pw:
        return jsonify({"error":"Current password is required"}), 400
    if not new_pw:
        return jsonify({"error":"New password is required"}), 400
    if len(new_pw) < 4:
        return jsonify({"error":"New password must be at least 4 characters"}), 400
    if new_pw != confirm_pw:
        return jsonify({"error":"Passwords do not match"}), 400

    users = load_users()
    uid = u["id"]
    if users[uid]["password"] != hp(current_pw):
        return jsonify({"error":"Current password is incorrect"}), 401

    users[uid]["password"] = hp(new_pw)
    save_users(users)
    return jsonify({"ok":True})

@app.get("/api/auth/me")
def api_me():
    u = cur_user()
    if not u: return jsonify({"error":"Not logged in"}), 401
    # Ensure role is always set — fix on-the-fly if missing
    if "role" not in u:
        users = load_users()
        # Check if this is the only user or first user — make them admin
        has_admin = any(uu.get("role") == "admin" for uu in users.values())
        if not has_admin:
            u["role"] = "admin"
        else:
            u["role"] = "member"
        users[u["id"]]["role"] = u["role"]
        save_users(users)
        print(f"[auth/me] Set role={u['role']} for {u.get('username')}")
    ak = u.get("anthropic_api_key","")
    return jsonify({"id":u["id"], "name":u["name"],
                    "username":u.get("username",""), "avatar":u["avatar"],
                    "role":u.get("role","member"),
                    "email":u.get("email",""),
                    "created_at":u.get("created_at",""),
                    "has_api_key": bool(ak),
                    "api_key_masked": ("sk-ant-..." + ak[-4:]) if len(ak) > 8 else ""})

# =============================================================================
#  API ROUTES
# =============================================================================

# ── PROJECT UNLOCK ────────────────────────────────────────────────────────────
@app.get("/api/projects")
def api_list_projects():
    projs = all_projects()
    unlocked = get_unlocked()
    u = cur_user()
    uid = u["id"] if u else ""
    role = u.get("role","member") if u else "member"
    out = []
    for p in projs:
        allowed = p.get("allowed_users", [])
        if role != "admin" and uid not in allowed:
            continue
        safe = {k:v for k,v in p.items() if k not in ("password","unlocked_projects")}
        safe["locked"] = False
        safe["is_owner"] = p.get("owner_id") == uid
        # Count live TC files and runs so project cards show correct numbers
        try:
            safe["tc_count"] = len(list(tcd(p["id"]).glob("*.json"))) if tcd(p["id"]).exists() else 0
        except Exception:
            safe["tc_count"] = 0
        try:
            safe["run_count"] = len(list(rund(p["id"]).glob("*.json"))) if rund(p["id"]).exists() else 0
        except Exception:
            safe["run_count"] = 0
        out.append(safe)
    return jsonify(out)

@app.post("/api/projects/<pid>/unlock")
def api_unlock(pid):
    p = lp(pid)
    if not p: return jsonify({"error":"Not found"}), 404
    b = request.json or {}
    entered_user = b.get("username","").strip()
    entered_pass = b.get("password","")
    if not entered_user:
        return jsonify({"error":"Username is required"}), 400
    if not entered_pass:
        return jsonify({"error":"Password is required"}), 400
    if p.get("username") != entered_user or p.get("password") != hp(entered_pass):
        return jsonify({"error":"Incorrect username or password. These are the credentials set when this project was created."}), 401
    unlock(pid)
    return jsonify({"ok":True, "name":p["name"]})

@app.post("/api/projects")
@login_required
def api_create_project():
    # Only admin can create projects
    u = cur_user()
    if not u: return jsonify({"error":"Login required"}), 401
    if u.get("role") != "admin":
        return jsonify({"error":"Only admin can create projects"}), 403
    b = request.json or {}
    name = b.get("name","").strip()
    if not name:
        return jsonify({"error":"Project name is required"}), 400
    if len(name) < 2:
        return jsonify({"error":"Project name must be at least 2 characters"}), 400
    pid = uuid.uuid4().hex[:10]
    data = {
        "id":           pid,
        "name":         name,
        "description":  b.get("description",""),
        "color":        b.get("color","#3B82F6"),
        "created_at":   datetime.now().isoformat(),
        "owner_id":     u["id"],
        "allowed_users":[u["id"]]   # owner always has access
    }
    sp(pid, data)
    tcd(pid).mkdir(parents=True, exist_ok=True)
    rund(pid).mkdir(parents=True, exist_ok=True)
    st(pid, {"fields": DEFAULT_FIELDS})
    lfolders(pid)   # init master suite
    return jsonify(data)

@app.get("/api/projects/<pid>")
@proj_auth
def api_get_project(pid):
    p = lp(pid)
    if not p: return jsonify({"error":"Not found"}), 404
    # Auto-sync template options whenever project is opened
    _sync_template_options(pid)
    return jsonify({k:v for k,v in p.items() if k!="password"})

def _sync_template_options(pid):
    """Force-clean and save the template on disk. Called when project is opened."""
    try:
        t = lj(tmpf(pid))
        if not t: return
        clean = _clean_fields(t.get("fields", []))
        if clean != t.get("fields", []):
            t["fields"] = clean
            st(pid, t)
        return
 
    except Exception:
        pass

@app.put("/api/projects/<pid>")
@proj_auth
def api_update_project(pid):
    p = lp(pid)
    if not p: return jsonify({"error":"Not found"}),404
    b = request.json or {}
    for k in ("name","description","color"): 
        if k in b: p[k] = b[k]
    if b.get("new_password"):
        p["password"] = hp(b["new_password"])
    sp(pid, p); return jsonify({k:v for k,v in p.items() if k!="password"})

@app.delete("/api/projects/<pid>")
def api_delete_project(pid):
    # No auth required to delete — just need to know the project ID
    d = pp(pid)
    if d.exists(): shutil.rmtree(d)
    return jsonify({"ok":True})

# ── TEMPLATE ──────────────────────────────────────────────────────────────────
@app.get("/api/projects/<pid>/template")
@login_required
@proj_auth
def api_get_tmpl(pid): return jsonify(lt(pid))

@app.put("/api/projects/<pid>/template")
@login_required
@proj_auth
def api_save_tmpl(pid): st(pid, request.json or {}); return jsonify({"ok":True})

@app.post("/api/projects/<pid>/template/reset")
@login_required
@proj_auth
def api_reset_tmpl(pid):
    """Reset template to DEFAULT_FIELDS — also updates existing template options."""
    st(pid, {"fields": DEFAULT_FIELDS})
    return jsonify({"ok": True})

@app.post("/api/projects/<pid>/template/sync")
@login_required
@proj_auth
def api_sync_tmpl(pid):
    """Sync template options from DEFAULT_FIELDS without losing customizations."""
    t = lj(tmpf(pid)) or {"fields": DEFAULT_FIELDS}
    default_map = {f["key"]: f for f in DEFAULT_FIELDS}
    for sf in t.get("fields", []):
        df = default_map.get(sf["key"])
        if df and sf.get("type") == "select":
            sf["options"] = df.get("options", sf.get("options", []))
    st(pid, t)
    return jsonify({"ok": True, "synced": len(t.get("fields", []))})

# ── FOLDERS ───────────────────────────────────────────────────────────────────
@app.get("/api/projects/<pid>/folders")
@login_required
@proj_auth
def api_list_folders(pid): return jsonify(lfolders(pid))

@app.post("/api/projects/<pid>/folders")
@login_required
@proj_auth
def api_create_folder(pid):
    b = request.json or {}; fid = uuid.uuid4().hex[:8]
    folders = lfolders(pid)
    f = {"id":fid,
         "name":b.get("name","New Section"),
         "color":b.get("color","#10B981"),
         "type":b.get("type","sprint"),
         "parent_id":b.get("parent_id",""),   # empty = top-level sprint
         "description":b.get("description",""),
         "created_at":datetime.now().isoformat()}
    folders.append(f); sfolders(pid, folders); return jsonify(f)

@app.put("/api/projects/<pid>/folders/<fid>")
@login_required
@proj_auth
def api_rename_folder(pid, fid):
    """Rename a folder/section."""
    b = request.json or {}
    folders = lfolders(pid)
    for f in folders:
        if f["id"] == fid:
            if "name"  in b: f["name"]  = b["name"].strip() or f["name"]
            if "color" in b: f["color"] = b["color"]
            sfolders(pid, folders)
            return jsonify(f)
    return jsonify({"error":"Folder not found"}), 404

@app.put("/api/projects/<pid>/folders/<fid>")
@login_required
@proj_auth
def api_update_folder(pid, fid):
    folders = lfolders(pid)
    for f in folders:
        if f["id"] == fid:
            b = request.json or {}
            for k in ("name","color","description"):
                if k in b: f[k] = b[k]
            sfolders(pid, folders); return jsonify(f)
    return jsonify({"error":"Not found"}), 404

@app.delete("/api/projects/<pid>/folders/<fid>")
@login_required
@proj_auth
def api_delete_folder(pid, fid):
    if fid == "master":
        return jsonify({"error":"Cannot delete Master Suite"}), 400
    folders = [f for f in lfolders(pid) if f["id"] != fid]
    sfolders(pid, folders)
    for tc in all_tcs(pid):
        if tc.get("folder_id") == fid:
            tc["folder_id"] = "master"; tc["updated_at"] = datetime.now().isoformat()
            sj(tcp(pid, tc["id"]), tc)
    return jsonify({"ok":True})

@app.get("/api/projects/<pid>/folders/<fid>/testcases")
@login_required
@proj_auth
def api_folder_tcs(pid, fid):
    tcs = all_tcs(pid)
    if fid == "master":
        # Master shows: cases assigned to master + cases pinned to master from sprints
        return jsonify([t for t in tcs
                        if t.get("folder_id","master") == "master" or t.get("also_in_master")])
    # Sprint folder shows only its own cases (regardless of also_in_master)
    return jsonify([t for t in tcs if t.get("folder_id","master") == fid])

@app.get("/api/projects/<pid>/alltestcases")
@login_required
@proj_auth
def api_all_folder_tcs(pid):
    """Returns ALL test cases across all folders — for runs/export"""
    return jsonify(all_tcs(pid))

# ── TEST CASES ────────────────────────────────────────────────────────────────
@app.get("/api/projects/<pid>/testcases")
@login_required
@proj_auth
def api_list_tcs(pid): return jsonify(all_tcs(pid))

@app.post("/api/projects/<pid>/testcases")
@login_required
@proj_auth
def api_create_tc(pid):
    b = request.json or {}; tid = uuid.uuid4().hex[:10]
    folder_id_tc = b.get("folder_id","master")
    tc = {"id":tid,"test_case_id":b.get("test_case_id",next_tcid(pid)),
          "title":b.get("title",""),
          "created_at":datetime.now().isoformat(),
          "updated_at":datetime.now().isoformat(),
          "status":"Not Executed","actual_result":"",
          "folder_id":folder_id_tc}
    for f in lt(pid)["fields"]:
        if f["key"] not in tc: tc[f["key"]] = b.get(f["key"],"")
    # Auto-set sprint from folder name if not provided
    if not tc.get("sprint") and folder_id_tc != "master":
        folders = lfolders(pid)
        folder_name = next((f["name"] for f in folders if f["id"] == folder_id_tc), "")
        if folder_name: tc["sprint"] = folder_name
    sj(tcp(pid,tid), tc); return jsonify(tc)

@app.put("/api/projects/<pid>/testcases/<tid>")
@login_required
@proj_auth
def api_update_tc(pid, tid):
    tc = lj(tcp(pid,tid))
    if not tc: return jsonify({"error":"Not found"}), 404
    b = request.json or {}
    tc.update({k:v for k,v in b.items() if k not in ("id","created_at")})
    tc["updated_at"] = datetime.now().isoformat()
    sj(tcp(pid,tid), tc); return jsonify(tc)

@app.delete("/api/projects/<pid>/testcases/<tid>")
@login_required
@proj_auth
def api_delete_tc(pid, tid):
    """Context-aware delete:
    - from_folder=master + TC belongs to sprint (folder_id != master) → always only unpin/remove from master view, NEVER delete file
    - from_folder=master + TC lives in master (folder_id == master)   → true delete
    - from_folder=sprint_id → true delete from sprint
    """
    from_folder = request.args.get("from_folder", "")
    tc = lj(tcp(pid, tid))
    if not tc: return jsonify({"ok":True, "action":"already_gone"})

    tc_folder = tc.get("folder_id", "master")

    if from_folder == "master":
        if tc_folder != "master":
            # TC belongs to a sprint — deleting from master only removes it from master view
            # This handles both also_in_master=True AND cases that slipped into master view
            tc["also_in_master"] = False
            tc["updated_at"] = datetime.now().isoformat()
            sj(tcp(pid, tid), tc)
            return jsonify({"ok":True, "action":"unpinned"})
        else:
            # TC genuinely lives in master (no sprint copy) — true delete
            p = tcp(pid, tid)
            if p.exists(): p.unlink()
            return jsonify({"ok":True, "action":"deleted"})
    else:
        # Deleting from a sprint folder — true delete
        p = tcp(pid, tid)
        if p.exists(): p.unlink()
        return jsonify({"ok":True, "action":"deleted"})

@app.delete("/api/projects/<pid>/testcases")
@login_required
@proj_auth
def api_bulk_delete(pid):
    body = request.json or {}
    ids = body.get("ids", [])
    from_folder = body.get("from_folder", "")
    unpinned = 0; deleted = 0
    for tid in ids:
        tc = lj(tcp(pid, tid))
        if not tc: continue
        tc_folder = tc.get("folder_id", "master")
        if from_folder == "master":
            if tc_folder != "master":
                # Sprint TC showing in master — only unpin, never delete file
                tc["also_in_master"] = False
                tc["updated_at"] = datetime.now().isoformat()
                sj(tcp(pid, tid), tc); unpinned += 1
            else:
                # Genuine master TC — true delete
                p = tcp(pid, tid)
                if p.exists(): p.unlink(); deleted += 1
        else:
            # Sprint delete — true delete
            p = tcp(pid, tid)
            if p.exists(): p.unlink(); deleted += 1
    return jsonify({"ok":True, "deleted":deleted, "unpinned":unpinned})

@app.post("/api/projects/<pid>/testcases/<tid>/move")
@login_required
@proj_auth
def api_move_tc(pid, tid):
    """Move OR pin test case. action=pin_master keeps it in sprint AND adds to master.
       action=move changes folder_id. action=unpin_master removes from master only."""
    tc = lj(tcp(pid,tid))
    if not tc: return jsonify({"error":"Not found"}), 404
    b = request.json or {}
    action = b.get("action", "move")

    if action == "pin_master":
        # Keep in current sprint, also show in master
        tc["also_in_master"] = True
    elif action == "unpin_master":
        # Remove from master view but keep in sprint
        tc["also_in_master"] = False
    else:
        # Regular move — change folder, clear pin flag
        tc["folder_id"] = b.get("folder_id", "master")
        tc["also_in_master"] = False

    tc["updated_at"] = datetime.now().isoformat()
    sj(tcp(pid,tid), tc); return jsonify(tc)

# ── IMPORT / EXPORT ───────────────────────────────────────────────────────────
@app.post("/api/projects/<pid>/import")
@login_required
@proj_auth
def api_import(pid):
    fmt = request.args.get("format","json")
    folder_id = request.args.get("folder_id","master")
    fields = lt(pid)["fields"]
    tcs = []

    if fmt == "json":
        data = request.json
        rl = data if isinstance(data,list) else data.get("test_cases",data.get("data",[data])) if isinstance(data,dict) else []
        for raw in rl:
            tid = uuid.uuid4().hex[:10]
            raw.update({"id":tid,"updated_at":datetime.now().isoformat(),"folder_id":folder_id})
            raw.setdefault("created_at",datetime.now().isoformat())
            raw.setdefault("test_case_id",next_tcid(pid))
            raw.setdefault("status","Not Executed")
            # Never auto-pin to master — user must explicitly copy
            raw["also_in_master"] = False
            sj(tcp(pid,tid), raw); tcs.append(raw)
    elif fmt == "csv":
        for raw in imp_csv(request.data.decode("utf-8"), fields):
            raw.setdefault("test_case_id",next_tcid(pid))
            raw["folder_id"] = folder_id
            raw["also_in_master"] = False
            sj(tcp(pid,raw["id"]), raw); tcs.append(raw)
    elif fmt == "xlsx":
        for raw in imp_xlsx(request.data, fields):
            raw.setdefault("test_case_id",next_tcid(pid))
            raw["folder_id"] = folder_id
            raw["also_in_master"] = False
            sj(tcp(pid,raw["id"]), raw); tcs.append(raw)

    # Auto-set sprint field from folder name if not already in data
    if tcs and folder_id != "master":
        folders = lfolders(pid)
        folder_name = next((f["name"] for f in folders if f["id"] == folder_id), "")
        for tc in tcs:
            if not tc.get("sprint") and folder_name:
                tc["sprint"] = folder_name
                sj(tcp(pid, tc["id"]), tc)

    # After import: rebuild template from the actual keys that were imported
    if tcs:
        _rebuild_template_from_data(pid, tcs)

    return jsonify({"imported":len(tcs)})


def _rebuild_template_from_data(pid, tcs):
    """After import: update project template to match the imported data fields exactly.
    Merges imported keys with DEFAULT_FIELDS — no duplicates, correct labels."""
    try:
        # Collect all keys that appear in imported data (excluding internal keys)
        INTERNAL = {"id","created_at","updated_at","folder_id","source","also_in_master"}
        imported_keys = []
        seen = set()
        for tc in tcs:
            for k in tc.keys():
                if k not in INTERNAL and k not in seen:
                    imported_keys.append(k)
                    seen.add(k)

        # Build field definitions for each imported key
        default_map = {f["key"]: f for f in DEFAULT_FIELDS}

        # Label map for keys that might come from CSV with different names
        LABEL_MAP = {
            "test_case_id":  "Test Case ID",
            "title":         "Test Scenario",
            "section":       "Feature",
            "sub_feature":   "Sub Feature",
            "priority":      "Priority",
            "category":      "Category",
            "test_type":     "Type",
            "description":   "Test Case Description",
            "preconditions": "Pre-conditions",
            "test_steps":    "Test Steps",
            "expected_result":"Expected Result",
            "actual_result": "Actual Result",
            "status":        "Status",
            "assigned_to":   "Assigned To",
            "device":        "Device",
            "notes":         "Notes",
        }

        # Build fields in DEFAULT_FIELDS order (logical display order)
        # 1. First add all DEFAULT fields that appear in imported data
        # 2. Then add any extra imported keys not in DEFAULT
        # 3. Finally add remaining DEFAULT fields not in imported data
        present_imported = set(imported_keys)

        new_fields = []
        seen_keys = set()

        # Pass 1: DEFAULT fields in their defined order, only if imported
        for df in DEFAULT_FIELDS:
            if df["key"] in present_imported:
                new_fields.append(dict(df))
                seen_keys.add(df["key"])

        # Pass 2: extra imported keys not in DEFAULT (custom columns)
        for key in imported_keys:
            if key not in seen_keys:
                label = LABEL_MAP.get(key, key.replace("_"," ").title())
                new_fields.append({"key":key,"label":label,"type":"text","width":20,"required":False})
                seen_keys.add(key)

        # Pass 3: remaining DEFAULT fields not in imported data (keep for completeness)
        for df in DEFAULT_FIELDS:
            if df["key"] not in seen_keys:
                new_fields.append(dict(df))
                seen_keys.add(df["key"])

        # Save the clean template
        st(pid, {"fields": new_fields})
    except Exception as e:
        print(f"[import] Template rebuild error: {e}")

@app.get("/api/projects/<pid>/export")
@login_required
@proj_auth
def api_export(pid):
    fmt = request.args.get("format","xlsx")
    fid = request.args.get("folder_id","")
    tcs_all = all_tcs(pid)
    folders = lfolders(pid)

    # Use same filtering as the folder view
    if not fid or fid == "master":
        # Master: TCs in master OR pinned from sprints
        tcs = [t for t in tcs_all
               if t.get("folder_id","master") == "master" or t.get("also_in_master")]
        if not tcs:
            # Fallback: if nothing explicitly in master, export everything
            tcs = tcs_all
    else:
        # Sprint folder: exact match + sub-folder TCs
        tcs = [t for t in tcs_all if t.get("folder_id") == fid]
        sub_ids = {f["id"] for f in folders if f.get("parent_id") == fid}
        if sub_ids:
            tcs = tcs + [t for t in tcs_all if t.get("folder_id") in sub_ids]

    # Sort by test_case_id numerically
    import re as _re2
    def _tc_num(t):
        m = _re2.search(r"\d+", t.get("test_case_id",""))
        return int(m.group()) if m else 0
    tcs = sorted(tcs, key=_tc_num)

    proj = lp(pid); fields = lt(pid)["fields"]
    pname = proj["name"] if proj else "Project"
    if fmt == "pdf":
        try:
            buf = to_pdf(tcs, pname, summary=comp_sum(tcs))
        except Exception as e:
            return jsonify({"error":f"PDF generation failed: {e}. Run: pip install reportlab"}), 500
        return send_file(buf, as_attachment=True, download_name=f"report_{pid}.pdf",
                         mimetype="application/pdf")
    elif fmt == "json":
        out = json.dumps({"project":pname,"test_cases":tcs,
                          "exported_at":datetime.now().isoformat()}, indent=2)
        return Response(out, mimetype="application/json",
                        headers={"Content-Disposition":f'attachment;filename="testcases_{pid}.json"'})
    elif fmt == "csv":
        si = io.StringIO()
        labels = [f["label"] for f in fields]
        keys   = [f["key"]   for f in fields]
        w = csv.writer(si)
        w.writerow(labels)
        for tc in tcs:
            w.writerow([tc.get(k,"") for k in keys])
        return Response(si.getvalue(), mimetype="text/csv",
                        headers={"Content-Disposition":f'attachment;filename="testcases_{pid}.csv"'})
    else:
        wb = to_xlsx(tcs, fields, pname)
        buf = io.BytesIO(); wb.save(buf); buf.seek(0)
        return send_file(buf, as_attachment=True, download_name=f"testcases_{pid}.xlsx",
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ── TEST RUNS ─────────────────────────────────────────────────────────────────
@app.get("/api/projects/<pid>/runs")
@login_required
@proj_auth
def api_list_runs(pid):
    runs = all_runs(pid)
    # Build folder map to resolve sub-folder → top-level sprint
    folders = {f["id"]: f for f in lfolders(pid)}

    def top_level_folder(fid):
        """Walk up the folder tree to find the top-level sprint folder."""
        visited = set()
        while fid and fid != "master" and fid not in visited:
            visited.add(fid)
            f = folders.get(fid)
            if not f:
                break
            parent = f.get("parent_id", "")
            if not parent or parent == "master" or parent == "":
                return fid  # fid IS the top-level sprint
            fid = parent  # climb up
        return fid

    lite = []
    for run in runs:
        fid = run.get("folder_id", "")

        # Step 1: If no folder_id, infer from the TC snapshot's folder_ids
        if not fid or fid == "master":
            folder_count = {}
            for tc in run.get("test_cases", []):
                tf = tc.get("folder_id", "")
                if tf and tf != "master":
                    folder_count[tf] = folder_count.get(tf, 0) + 1
            if folder_count:
                fid = max(folder_count, key=folder_count.get)

        # Step 2: Resolve fid to its top-level sprint (handles sub-folders)
        if fid and fid != "master":
            fid = top_level_folder(fid)

        # Step 3: Compute summary if missing
        summary = run.get("summary")
        if not summary or not summary.get("counts"):
            summary = comp_sum(run.get("test_cases", []))

        # Step 4: Build status_counts directly on summary for easy dashboard access
        counts = summary.get("counts", {})

        # Return lite object — summary + metadata, no full test_cases array
        lite.append({
            "id":          run.get("id"),
            "name":        run.get("name", ""),
            "description": run.get("description", ""),
            "folder_id":   fid,
            "created_at":  run.get("created_at", ""),
            "updated_at":  run.get("updated_at", ""),
            "summary":     summary,
            # Also expose counts at top level so dashboard never needs test_cases
            "pass":        counts.get("Pass", 0),
            "fail":        counts.get("Fail", 0),
            "blocked":     counts.get("Blocked", 0),
            "skipped":     counts.get("Skipped", 0),
            "not_executed": counts.get("Not Executed", 0),
            "total":       summary.get("total", 0),
            "pass_rate":   summary.get("pass_rate", 0),
        })
    return jsonify(lite)

@app.post("/api/projects/<pid>/runs")
@login_required
@proj_auth
def api_create_run(pid):
    b = request.json or {}; rid = uuid.uuid4().hex[:10]
    tc_ids = b.get("tc_ids")
    tcs_src = [lj(tcp(pid,t)) for t in tc_ids] if tc_ids else all_tcs(pid)
    tcs_src = [t for t in tcs_src if t]
    snap = [{**dict(t),"status":"Not Executed","actual_result":"","run_notes":"","evidence_link":""} for t in tcs_src]
    run = {"id":rid,"name":b.get("name",f"Run {datetime.now().strftime('%Y-%m-%d %H:%M')}"),
           "description":b.get("description",""),"project_id":pid,
           "folder_id":b.get("folder_id",""),
           "test_cases":snap,"summary":comp_sum(snap),
           "created_at":datetime.now().isoformat(),"updated_at":datetime.now().isoformat()}
    sj(rp(pid,rid), run); return jsonify(run)

@app.get("/api/projects/<pid>/runs/<rid>")
@login_required
@proj_auth
def api_get_run(pid,rid):
    r = lj(rp(pid,rid))
    return jsonify(r) if r else (jsonify({"error":"Not found"}),404)

@app.put("/api/projects/<pid>/runs/<rid>")
@login_required
@proj_auth
def api_update_run(pid,rid):
    run = lj(rp(pid,rid))
    if not run: return jsonify({"error":"Not found"}),404
    b = request.json or {}
    if "test_cases" in b:
        u = cur_user()
        uname = u["name"] if u else "Unknown"
        # Tag each executed test case with executor name + timestamp
        for tc in b["test_cases"]:
            if tc.get("status") not in ("Not Executed", "") and not tc.get("executed_by"):
                tc["executed_by"] = uname
                tc["executed_at"] = datetime.now().isoformat()
        run["test_cases"]=b["test_cases"]; run["summary"]=comp_sum(b["test_cases"])
    for k in ("name","description"):
        if k in b: run[k]=b[k]
    run["updated_at"]=datetime.now().isoformat(); sj(rp(pid,rid),run); return jsonify(run)

@app.delete("/api/projects/<pid>/runs/<rid>")
@login_required
@proj_auth
def api_delete_run(pid,rid):
    p=rp(pid,rid)
    if p.exists(): p.unlink()
    return jsonify({"ok":True})

@app.get("/api/projects/<pid>/runs/<rid>/export")
@login_required
@proj_auth
def api_export_run(pid,rid):
    run=lj(rp(pid,rid))
    if not run: return jsonify({"error":"Not found"}),404
    proj=lp(pid); pname=proj["name"] if proj else "Project"
    fmt=request.args.get("format","xlsx")
    if fmt=="pdf":
        try:
            buf=to_pdf(run["test_cases"],pname,run_name=run.get("name","Run"),summary=run.get("summary"))
        except Exception as e:
            return jsonify({"error":f"PDF failed: {e}"}), 500
        return send_file(buf,as_attachment=True,download_name=f"run_{rid}.pdf",
                         mimetype="application/pdf")
    fields=lt(pid)["fields"]
    wb=to_xlsx(run["test_cases"],fields,pname,run.get("name","Run"))
    buf=io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf,as_attachment=True,download_name=f"run_{rid}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ── STATS ─────────────────────────────────────────────────────────────────────
@app.get("/api/projects/<pid>/stats")
def api_stats(pid):
    tcs=all_tcs(pid); runs=all_runs(pid); total=len(tcs)
    pri={}; sta={}; fc={}
    for tc in tcs:
        p=tc.get("priority","?"); pri[p]=pri.get(p,0)+1
        s=tc.get("status","Not Executed"); sta[s]=sta.get(s,0)+1
        fid=tc.get("folder_id","master"); fc[fid]=fc.get(fid,0)+1
    return jsonify({"total":total,"priority":pri,"status":sta,
                    "runs":len(runs),"folders":fc,"folder_list":lfolders(pid)})

# ── AI ────────────────────────────────────────────────────────────────────────
@app.post("/api/fetch-story")
def api_fetch_story():
    b=request.json or {}
    try:
        return jsonify(fetch_gh(b["repo"],int(b["issue_number"]),b.get("github_token") or None))
    except requests.HTTPError as e:
        code = e.response.status_code
        if code == 401: msg = "Invalid GitHub token — check it has 'repo' scope."
        elif code == 404: msg = "Repository or issue not found. Check the repo name and issue number."
        elif code == 403: msg = "GitHub API rate limit exceeded. Add a GitHub token or wait a few minutes."
        else: msg = f"GitHub error {code}: {e.response.text[:200]}"
        return jsonify({"error": msg}), 400
    except requests.exceptions.ConnectionError:
        return jsonify({"error":"Cannot reach GitHub API. Check your internet connection."}), 503
    except requests.exceptions.Timeout:
        return jsonify({"error":"GitHub API request timed out. Try again."}), 503
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.post("/api/projects/<pid>/generate")
@login_required
@proj_auth
def api_generate(pid):
    """Generate test cases and return them for preview — does NOT save to disk."""
    b=request.json or {}
    # Use key from request (user's personal key sent by frontend)
    # Falls back to shared key only if user has none
    u = cur_user()
    user_key = ""
    if u:
        users_data = load_users()
        user_key = users_data.get(u["id"],{}).get("anthropic_api_key","").strip()
    ak = b.get("anthropic_api_key","").strip() or user_key
    story=b.get("story"); fid=b.get("folder_id","master")
    title=b.get("title","").strip()
    if not ak: return jsonify({"error":"No API key configured. Go to Settings to add your Anthropic API key."}),400
    if not story: return jsonify({"error":"Story required"}),400
    # If story is a plain string and we have a title, enrich it
    if isinstance(story, str) and title:
        enriched = {"title": title, "description": "", "acceptance_criteria": story}
        story = enriched
    try: raw_list=gen_ai(story,lt(pid)["fields"],ak)
    except Exception as e: return jsonify({"error":f"AI error: {e}"}),500
    # Assign IDs and sequential test_case_ids but DO NOT save yet
    n=len(all_tcs(pid))+1
    for i,raw in enumerate(raw_list):
        raw.setdefault("id", uuid.uuid4().hex[:10])
        raw.setdefault("test_case_id", f"TC-{n+i:03d}")
        raw.setdefault("status","Not Executed")
        raw.setdefault("actual_result","")
        raw.setdefault("title","")
        raw.setdefault("section","")
        raw.setdefault("sub_feature","")
        raw.setdefault("test_type","")
        raw.setdefault("preconditions","")
        raw.setdefault("test_steps","")
        raw.setdefault("expected_result","")
        raw.setdefault("assigned_to","")
        raw.setdefault("notes","")
        raw["folder_id"] = fid
        raw["source"] = "ai"
    # Return for preview — user decides what to do next
    return jsonify({"preview": raw_list, "count": len(raw_list), "folder_id": fid})

@app.post("/api/projects/<pid>/generate/save")
@login_required
@proj_auth
def api_generate_save(pid):
    """Save AI-generated test cases that user approved in the preview."""
    b = request.json or {}
    tcs_to_save = b.get("test_cases", [])
    if not tcs_to_save:
        return jsonify({"error":"No test cases to save"}), 400
    saved = []
    for raw in tcs_to_save:
        tid = raw.get("id") or uuid.uuid4().hex[:10]
        raw["id"] = tid
        raw.setdefault("created_at", datetime.now().isoformat())
        raw["updated_at"] = datetime.now().isoformat()
        sj(tcp(pid,tid), raw)
        saved.append(raw)
    if saved:
        _rebuild_template_from_data(pid, saved)
    return jsonify({"saved": len(saved)})

# ── PROJECT ACCESS MANAGEMENT ────────────────────────────────────────────────
@app.get("/api/users")
def api_list_users():
    """List all users (for admin to grant access). Returns safe user info."""
    u = cur_user()
    if not u: return jsonify({"error":"Login required"}), 401
    users = load_users()
    return jsonify([{"id":v["id"],"name":v["name"],"username":v["username"],
                     "avatar":v["avatar"],"role":v.get("role","member")}
                    for v in users.values()])

@app.post("/api/projects/<pid>/access/grant")
@login_required
def api_grant_access(pid):
    """Grant a user access to a project. Admin or project owner only."""
    u = cur_user()
    p = lp(pid)
    if not p: return jsonify({"error":"Project not found"}), 404
    if u.get("role") != "admin" and p.get("owner_id") != u["id"]:
        return jsonify({"error":"Only admin or project owner can grant access"}), 403
    b = request.json or {}
    target_uid = b.get("user_id","").strip()
    if not target_uid: return jsonify({"error":"user_id required"}), 400
    users = load_users()
    if target_uid not in users: return jsonify({"error":"User not found"}), 404
    allowed = p.get("allowed_users", [])
    if target_uid not in allowed:
        allowed.append(target_uid)
        p["allowed_users"] = allowed
        sp(pid, p)
    return jsonify({"ok":True, "allowed_users": allowed})

@app.post("/api/projects/<pid>/access/revoke")
@login_required
def api_revoke_access(pid):
    """Revoke a user's access to a project."""
    u = cur_user()
    p = lp(pid)
    if not p: return jsonify({"error":"Project not found"}), 404
    if u.get("role") != "admin" and p.get("owner_id") != u["id"]:
        return jsonify({"error":"Only admin or project owner can revoke access"}), 403
    b = request.json or {}
    target_uid = b.get("user_id","").strip()
    if not target_uid: return jsonify({"error":"user_id required"}), 400
    if target_uid == p.get("owner_id"):
        return jsonify({"error":"Cannot revoke access from project owner"}), 400
    allowed = [uid for uid in p.get("allowed_users",[]) if uid != target_uid]
    p["allowed_users"] = allowed
    sp(pid, p)
    return jsonify({"ok":True, "allowed_users": allowed})

@app.get("/api/projects/<pid>/access")
@login_required
def api_get_access(pid):
    """Get list of users who have access to this project."""
    p = lp(pid)
    if not p: return jsonify({"error":"Not found"}), 404
    users = load_users()
    allowed = p.get("allowed_users", [])
    result = []
    for uid in allowed:
        u2 = users.get(uid)
        if u2:
            result.append({"id":u2["id"],"name":u2["name"],
                           "username":u2["username"],"avatar":u2["avatar"],
                           "role": u2.get("role","member"),
                           "is_owner": uid == p.get("owner_id")})
    return jsonify(result)

@app.post("/api/admin/set-role")
@login_required
def api_set_role():
    """Admin can promote/demote users."""
    u = cur_user()
    if u.get("role") != "admin":
        return jsonify({"error":"Admin only"}), 403
    b = request.json or {}
    target_uid = b.get("user_id","")
    new_role = b.get("role","member")
    if new_role not in ("admin","member"):
        return jsonify({"error":"role must be admin or member"}), 400
    users = load_users()
    if target_uid not in users: return jsonify({"error":"User not found"}), 404
    users[target_uid]["role"] = new_role
    save_users(users)

    # If promoted to admin, grant access to ALL projects
    if new_role == "admin":
        for proj_dir in DATA_DIR.iterdir():
            if not proj_dir.is_dir(): continue
            pfile = proj_dir / "project.json"
            if pfile.exists():
                try:
                    p = json.loads(pfile.read_text())
                    allowed = p.get("allowed_users", [])
                    if target_uid not in allowed:
                        allowed.append(target_uid)
                        p["allowed_users"] = allowed
                        pfile.write_text(json.dumps(p, indent=2))
                except: pass

    return jsonify({"ok":True})

@app.delete("/api/admin/users/<target_uid>")
@login_required
def api_delete_user(target_uid):
    """Admin deletes a user account. Cannot delete yourself or the last admin."""
    u = cur_user()
    if u.get("role") != "admin":
        return jsonify({"error": "Admin only"}), 403
    if target_uid == u["id"]:
        return jsonify({"error": "You cannot delete your own account"}), 400

    users = load_users()
    if target_uid not in users:
        return jsonify({"error": "User not found"}), 404

    target = users[target_uid]

    # Prevent deleting the last admin
    if target.get("role") == "admin":
        admin_count = sum(1 for uu in users.values() if uu.get("role") == "admin")
        if admin_count <= 1:
            return jsonify({"error": "Cannot delete the last admin account"}), 400

    # Remove user from all project allowed_users lists
    for proj_dir in DATA_DIR.iterdir():
        if not proj_dir.is_dir(): continue
        pfile = proj_dir / "project.json"
        if pfile.exists():
            try:
                p = json.loads(pfile.read_text())
                allowed = p.get("allowed_users", [])
                if target_uid in allowed:
                    p["allowed_users"] = [x for x in allowed if x != target_uid]
                    pfile.write_text(json.dumps(p, indent=2))
            except: pass

    # Delete user account
    del users[target_uid]
    save_users(users)
    return jsonify({"ok": True, "deleted": target.get("name", target_uid)})

# ── USER INVITE SYSTEM ───────────────────────────────────────────────────────
@app.post("/api/admin/invite")
@login_required
def api_invite_user():
    """Admin invites a new user by email. Creates invite token, sends email."""
    u = cur_user()
    if u.get("role") != "admin":
        return jsonify({"error": "Admin only"}), 403
    b = request.json or {}
    email     = b.get("email","").strip().lower()
    project_ids = b.get("project_ids", [])  # optional: pre-grant access
    if not email:
        return jsonify({"error": "Email is required"}), 400
    if not re.match(r'^[^@]+@[^@]+[.][^@]+$', email):
        return jsonify({"error": "Invalid email address"}), 400

    # Check not already a user
    users = load_users()
    if any(uu.get("email","") == email for uu in users.values()):
        return jsonify({"error": f"{email} already has an account"}), 409

    # Check not already invited
    invites = load_invites()
    existing = next((v for v in invites.values()
                     if v["email"] == email and not v.get("used")), None)
    if existing:
        return jsonify({"error": f"Invite already sent to {email}. Resend?",
                        "token": existing["token"]}), 409

    # Create invite token
    token = secrets.token_urlsafe(32)
    invite = {
        "token":       token,
        "email":       email,
        "invited_by":  u["id"],
        "inviter_name":u["name"],
        "project_ids": project_ids,
        "created_at":  datetime.now().isoformat(),
        "used":        False,
    }
    invites[token] = invite
    save_invites(invites)

    # Send email
    base_url = request.host_url.rstrip("/")
    proj_name = ""
    if project_ids:
        p = lp(project_ids[0])
        if p: proj_name = p["name"]
    ok, err = send_invite_email(email, u["name"], token, proj_name, base_url)
    if not ok:
        # Still save invite — admin can share link manually
        invite_url = f"{base_url}/accept-invite?token={token}"
        return jsonify({"ok": True, "email_sent": False,
                        "warning": err, "invite_url": invite_url,
                        "token": token})

    return jsonify({"ok": True, "email_sent": True, "token": token})

@app.post("/api/admin/invite/resend")
@login_required
def api_resend_invite():
    """Resend invite email for a pending invite."""
    u = cur_user()
    if u.get("role") != "admin": return jsonify({"error":"Admin only"}), 403
    b = request.json or {}
    token = b.get("token","")
    invites = load_invites()
    invite = invites.get(token)
    if not invite: return jsonify({"error":"Invite not found"}), 404
    if invite.get("used"): return jsonify({"error":"Already used"}), 400
    base_url = request.host_url.rstrip("/")
    proj_name = ""
    if invite.get("project_ids"):
        p = lp(invite["project_ids"][0])
        if p: proj_name = p["name"]
    ok, err = send_invite_email(invite["email"], u["name"], token, proj_name, base_url)
    if not ok:
        invite_url = f"{base_url}/accept-invite?token={token}"
        return jsonify({"ok":True,"email_sent":False,"warning":err,"invite_url":invite_url})
    return jsonify({"ok":True,"email_sent":True})

@app.delete("/api/admin/invite/<token>")
@login_required
def api_cancel_invite(token):
    u = cur_user()
    if u.get("role") != "admin": return jsonify({"error":"Admin only"}), 403
    invites = load_invites()
    if token in invites:
        del invites[token]; save_invites(invites)
    return jsonify({"ok":True})

@app.get("/api/admin/invites")
@login_required
def api_list_invites():
    u = cur_user()
    if u.get("role") != "admin": return jsonify({"error":"Admin only"}), 403
    invites = load_invites()
    return jsonify(list(invites.values()))

@app.get("/api/invite/<token>")
def api_check_invite(token):
    """Public: check if invite token is valid (shown on accept page)."""
    invites = load_invites()
    invite = invites.get(token)
    if not invite: return jsonify({"error":"Invalid or expired invite link"}), 404
    if invite.get("used"): return jsonify({"error":"This invite has already been used"}), 410
    return jsonify({"email": invite["email"], "inviter": invite.get("inviter_name","Admin")})

@app.post("/api/invite/<token>/accept")
def api_accept_invite(token):
    """Public: accept invite — creates user account."""
    invites = load_invites()
    invite  = invites.get(token)
    if not invite: return jsonify({"error":"Invalid invite link"}), 404
    if invite.get("used"): return jsonify({"error":"Invite already used"}), 410

    b = request.json or {}
    name     = b.get("name","").strip()
    username = b.get("username","").strip().lower()
    password = b.get("password","")
    if not name:     return jsonify({"error":"Full name required"}), 400
    if not username: return jsonify({"error":"Username required"}), 400
    if len(username) < 3: return jsonify({"error":"Username must be 3+ characters"}), 400
    if not re.match(r'^[a-z0-9_]+$', username):
        return jsonify({"error":"Username: letters, numbers and _ only"}), 400
    if not password or len(password) < 4:
        return jsonify({"error":"Password must be 4+ characters"}), 400

    users = load_users()
    if any(uu["username"] == username for uu in users.values()):
        return jsonify({"error":f'Username "{username}" already taken'}), 409

    uid = uuid.uuid4().hex[:12]
    user = {"id":uid, "name":name, "username":username,
            "password":hp(password), "email":invite["email"],
            "created_at":datetime.now().isoformat(),
            "avatar":name[0].upper(), "role":"member"}
    users[uid] = user
    save_users(users)

    # Grant access to invited projects
    for pid in invite.get("project_ids",[]):
        p = lp(pid)
        if p:
            allowed = p.get("allowed_users",[])
            if uid not in allowed:
                allowed.append(uid)
                p["allowed_users"] = allowed
                sp(pid, p)

    # Mark invite used
    invite["used"] = True
    invite["used_by"] = uid
    invite["used_at"] = datetime.now().isoformat()
    save_invites(invites)

    # Auto-login
    session["uid"] = uid
    session.permanent = True
    return jsonify({"ok":True, "id":uid, "name":name,
                    "username":username, "avatar":user["avatar"], "role":"member"})

# ── CONFIG / ADMIN ───────────────────────────────────────────────────────────
@app.get("/api/config/ai-status")
def api_ai_status():
    """Returns whether a shared API key is configured (without revealing it)."""
    key = get_shared_api_key()
    if key:
        masked = key[:8] + "..." + key[-4:] if len(key) > 12 else "***"
        return jsonify({"configured": True, "masked": masked})
    return jsonify({"configured": False})

@app.post("/api/config/set-api-key")
def api_set_api_key():
    """Set the shared Anthropic API key. Only accessible to logged-in users."""
    u = cur_user()
    if not u: return jsonify({"error": "Login required"}), 401
    b = request.json or {}
    key = b.get("key", "").strip()
    if not key:
        return jsonify({"error": "API key is required"}), 400
    if not key.startswith("sk-ant-"):
        return jsonify({"error": "Invalid key format — should start with sk-ant-"}), 400
    cfg = load_config()
    cfg["anthropic_api_key"] = key
    save_config(cfg)
    return jsonify({"ok": True, "masked": key[:8] + "..." + key[-4:]})

@app.delete("/api/config/api-key")
def api_clear_api_key():
    u = cur_user()
    if not u: return jsonify({"error": "Login required"}), 401
    cfg = load_config()
    cfg.pop("anthropic_api_key", None)
    save_config(cfg)
    return jsonify({"ok": True})

@app.post("/api/config/smtp")
def api_set_smtp():
    """Configure SMTP email settings for invite emails."""
    u = cur_user()
    if not u: return jsonify({"error":"Login required"}), 401
    if u.get("role") != "admin": return jsonify({"error":"Admin only"}), 403
    b = request.json or {}
    cfg = load_config()
    for key in ("smtp_host","smtp_port","smtp_user","smtp_pass","smtp_from"):
        if key in b: cfg[key] = b[key]
    save_config(cfg)
    return jsonify({"ok":True})

@app.get("/api/config/google-client-id")
def api_google_client_id():
    """Return Google Client ID for frontend Sign In button (public endpoint)."""
    cid = get_google_client_id()
    return jsonify({"client_id": cid, "configured": bool(cid)})

@app.post("/api/config/google-client-id")
def api_set_google_client_id():
    """Admin sets Google OAuth Client ID."""
    u = cur_user()
    if not u or u.get("role") != "admin":
        return jsonify({"error":"Admin only"}), 403
    b = request.json or {}
    cid = b.get("client_id","").strip()
    cfg = load_config()
    cfg["google_client_id"] = cid
    save_config(cfg)
    return jsonify({"ok": True})

@app.get("/api/config/smtp")
def api_get_smtp():
    u = cur_user()
    if not u: return jsonify({"error":"Login required"}), 401
    cfg = load_config()
    return jsonify({
        "smtp_host": cfg.get("smtp_host",""),
        "smtp_port": cfg.get("smtp_port", 587),
        "smtp_user": cfg.get("smtp_user",""),
        "smtp_from": cfg.get("smtp_from",""),
        "configured": bool(cfg.get("smtp_host") and cfg.get("smtp_user"))
    })

@app.post("/api/config/smtp/test")
def api_test_smtp():
    u = cur_user()
    if not u: return jsonify({"error":"Login required"}), 401
    to_email = u.get("email") or (request.json or {}).get("email","")
    if not to_email: return jsonify({"error":"No email address — add your email to your profile"}), 400
    base_url = request.host_url.rstrip("/")
    ok, err = send_invite_email(to_email, u["name"], "test-token", "Test Project", base_url)
    if ok: return jsonify({"ok":True, "message":f"Test email sent to {to_email}"})
    return jsonify({"ok":False, "error":err}), 500

# ── EVIDENCE / ATTACHMENTS ───────────────────────────────────────────────────
EVIDENCE_DIR = DATA_DIR / "evidence"
EVIDENCE_DIR.mkdir(exist_ok=True)

@app.post("/api/projects/<pid>/runs/<rid>/evidence")
@login_required
@proj_auth
def api_upload_evidence(pid, rid):
    """Upload evidence file (screenshot/PDF) for a test case in a run."""
    tc_id = request.args.get("tc_id","")
    if not tc_id: return jsonify({"error":"tc_id required"}), 400
    file = request.files.get("file")
    if not file: return jsonify({"error":"No file uploaded"}), 400
    # Validate file type
    allowed = {".png",".jpg",".jpeg",".gif",".webp",".pdf",".mp4",".txt",".log"}
    ext = Path(file.filename).suffix.lower() if file.filename else ""
    if ext not in allowed:
        return jsonify({"error":f"File type {ext} not allowed. Use: {', '.join(allowed)}"}), 400
    # Save file
    ev_dir = EVIDENCE_DIR / pid / rid
    ev_dir.mkdir(parents=True, exist_ok=True)
    safe_name = f"{tc_id}_{uuid.uuid4().hex[:6]}{ext}"
    file_path = ev_dir / safe_name
    file.save(str(file_path))
    # Store metadata in run
    run = lj(rp(pid,rid))
    if run:
        ev_list = run.setdefault("evidence", [])
        u = cur_user()
        ev_list.append({"id":uuid.uuid4().hex[:8], "tc_id":tc_id,
                        "filename":safe_name, "original":file.filename,
                        "size":file_path.stat().st_size,
                        "uploaded_by":u["name"] if u else "Unknown",
                        "uploaded_at":datetime.now().isoformat()})
        sj(rp(pid,rid), run)
    return jsonify({"ok":True, "filename":safe_name, "original":file.filename})

@app.get("/api/projects/<pid>/runs/<rid>/evidence")
@login_required
@proj_auth
def api_list_evidence(pid, rid):
    """List all evidence for a run, optionally filtered by tc_id."""
    tc_id = request.args.get("tc_id","")
    run = lj(rp(pid,rid))
    if not run: return jsonify([])
    ev = run.get("evidence", [])
    if tc_id: ev = [e for e in ev if e.get("tc_id") == tc_id]
    return jsonify(ev)

@app.get("/api/projects/<pid>/runs/<rid>/evidence/<evid>")
@login_required
@proj_auth
def api_get_evidence(pid, rid, evid):
    """Download/view an evidence file."""
    run = lj(rp(pid,rid))
    if not run: return jsonify({"error":"Run not found"}), 404
    ev = next((e for e in run.get("evidence",[]) if e["id"]==evid), None)
    if not ev: return jsonify({"error":"Evidence not found"}), 404
    file_path = EVIDENCE_DIR / pid / rid / ev["filename"]
    if not file_path.exists(): return jsonify({"error":"File not found"}), 404
    return send_file(str(file_path), download_name=ev["original"],
                     as_attachment=False)  # inline view

@app.delete("/api/projects/<pid>/runs/<rid>/evidence/<evid>")
@login_required
@proj_auth
def api_delete_evidence(pid, rid, evid):
    """Delete an evidence file."""
    run = lj(rp(pid,rid))
    if not run: return jsonify({"error":"Run not found"}), 404
    ev = next((e for e in run.get("evidence",[]) if e["id"]==evid), None)
    if not ev: return jsonify({"error":"Not found"}), 404
    file_path = EVIDENCE_DIR / pid / rid / ev["filename"]
    if file_path.exists(): file_path.unlink()
    run["evidence"] = [e for e in run.get("evidence",[]) if e["id"]!=evid]
    sj(rp(pid,rid), run)
    return jsonify({"ok":True})

# ── SERVE UI ──────────────────────────────────────────────────────────────────
_UI_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "ui.html")

@app.get("/")
def index():
    try:
        html = open(_UI_PATH, encoding="utf-8").read()
    except FileNotFoundError:
        html = "<h1>ui.html not found — place ui.html next to app.py</h1>"
    return Response(html, mimetype="text/html; charset=utf-8")

@app.get("/accept-invite")
def accept_invite_page():
    """Serve the main app — JS checks for ?token param and shows invite screen."""
    try:
        html = open(_UI_PATH, encoding="utf-8").read()
    except FileNotFoundError:
        html = "<h1>ui.html not found</h1>"
    return Response(html, mimetype="text/html; charset=utf-8")

def migrate_all_templates():
    """On startup: clean all project templates, fix allowed_users, and fix user roles."""
    try:
        users = load_users()
        users_changed = False

        # ── Fix user roles ────────────────────────────────────────────────
        # If NO user has admin role (old data before role system), make the
        # earliest-created user admin
        has_admin = any(u.get("role") == "admin" for u in users.values())
        if not has_admin and users:
            # Sort by created_at to find the first user
            sorted_users = sorted(users.items(),
                                  key=lambda x: x[1].get("created_at",""))
            first_uid, first_user = sorted_users[0]
            first_user["role"] = "admin"
            users_changed = True
            print(f"[startup] Promoted {first_user.get('name','?')} to admin (first user, no admins found)")

        # Ensure all users have a role field
        for uid, u in users.items():
            if "role" not in u:
                u["role"] = "member"
                users_changed = True

        if users_changed:
            save_users(users)

        # Find admin users (after fixing)
        admin_ids = [uid for uid,u in users.items() if u.get("role") == "admin"]

        for proj_dir in DATA_DIR.iterdir():
            if not proj_dir.is_dir(): continue
            proj_file = proj_dir / "project.json"
            tmpl_file = proj_dir / "template.json"

            # Fix project allowed_users — ensure owner and all admins have access
            if proj_file.exists():
                try:
                    p = json.loads(proj_file.read_text())
                    changed = False
                    allowed = p.get("allowed_users", [])
                    owner_id = p.get("owner_id", "")

                    # Ensure owner is in allowed_users
                    if owner_id and owner_id not in allowed:
                        allowed.append(owner_id)
                        changed = True

                    # Ensure all admins have access to all projects
                    for aid in admin_ids:
                        if aid not in allowed:
                            allowed.append(aid)
                            changed = True

                    if changed:
                        p["allowed_users"] = allowed
                        proj_file.write_text(json.dumps(p, indent=2))
                        print(f"[startup] Fixed allowed_users for project {p.get('name', proj_dir.name)}")
                except Exception as e:
                    print(f"[startup] Project fix error {proj_dir.name}: {e}")

            # Fix template fields
            if tmpl_file.exists():
                try:
                    pid = proj_dir.name
                    t = lj(tmpf(pid))
                    if t:
                        clean = _clean_fields(t.get("fields", []))
                        if clean != t.get("fields", []):
                            t["fields"] = clean
                            st(pid, t)
                            print(f"[startup] Cleaned template for project {pid}")
                except Exception as e:
                    print(f"[startup] Template migration error: {e}")

    except Exception as e:
        print(f"[startup] Migration error: {e}")

@app.route('/favicon.ico')
def favicon():
    return '', 204

if __name__ == "__main__":
    port = 5050
    print("\n" + "="*52)
    print("  Tringhub Tests Management Tool")
    print(f"  ► Local:   http://127.0.0.1:{port}")
    print(f"  ► Network: http://0.0.0.0:{port}")
    print("="*52 + "\n")
    migrate_all_templates()
    app.run(debug=False, host='0.0.0.0', port=port, use_reloader=False)
