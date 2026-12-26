"""
Job Application Applier v2 - Streamlit (free deployable)
Architecture:
  Excel -> Streamlit Cloud UI (this file, HTML/CSS/JS inside Python)
        -> queue.json + runner.py download
        -> LOCAL runner (Playwright, visible browser on user's PC)
        -> pauses for Login / Captcha / OTP / Manual Review
        -> fills + (optionally) submits -> results.csv
        -> import results.csv back into Streamlit tracker

Why hybrid? Streamlit Cloud cannot open/control the user's browser,
keep LinkedIn/Naukri login cookies, or let the user solve captcha/OTP.
The local runner can. Everything else runs free on Streamlit Cloud.
"""
import io, re, json, zipfile, hashlib, html as html_lib
try:
    from rapidfuzz import fuzz
except Exception:
    fuzz = None
from datetime import date, datetime, timedelta
from urllib.parse import urlparse
import pandas as pd
import streamlit as st
from streamlit.components.v1 import html as st_html

st.set_page_config(page_title="Job Applier", page_icon="💼", layout="wide")

# ---------- CSS inside Python (F40 support) ----------
st.markdown("""
<style>
.block-container{padding-top:1.2rem;max-width:1250px}
.hero{background:linear-gradient(135deg,#0f2a43,#146356);color:#fff;padding:22px 26px;border-radius:16px;margin-bottom:16px}
.hero h1{margin:0;font-size:30px}.hero p{opacity:.92;margin:6px 0 0}
.card{background:#fff;border:1px solid #e3e8ee;border-radius:14px;padding:16px}
.small{color:#5b6b7a;font-size:13px}
div[data-testid="stMetric"]{background:#f4f8f7;border:1px solid #dcebe7;padding:12px;border-radius:12px}
</style>
<div class="hero"><h1>💼 Job Application Applier</h1>
<p>v2: Upload Excel → Headless analysis → Hybrid runner (headless direct ATS, visible for login/captcha/OTP) → Track everything.</p></div>
""", unsafe_allow_html=True)

COLS = ["company","role","link","apply_link","location","salary","deadline","jd","recruiter_email",
        "priority","portal","urgency","priority_score","ats_score","status","notes","follow_up","applied_on"]
SKILLS = ["python","sql","excel","power bi","tableau","tally","gst","tds","income tax","audit",
"accounting","sap","netsuite","oracle","java","javascript","react","node","aws","azure","docker",
"kubernetes","machine learning","data analysis","communication","sales","marketing","hr","recruitment"]
SENSITIVE = ["password","otp","captcha","aadhaar","aadhar","pan card","bank","account number","cvv","pin"]  # F16

FEATURES = [
"F01 Excel/CSV upload","F02 Column auto-mapping","F03 URL validation/normalisation","F04 Duplicate removal",
"F05 Portal detection","F06 Deadline urgency","F07 Priority scoring","F08 Blacklist companies",
"F09 Profile vault","F10 Profile JSON import/export","F11 Resume upload + text extraction","F12 Skill extraction",
"F13 Answer bank","F14 Document vault list","F15 Eligibility quick-check","F16 Sensitive-field guard",
"F17 ATS keyword score","F18 Missing-skills list","F19 Tailored cover letter","F20 Tailored summary",
"F21 Recruiter email draft","F22 Why-company/role draft","F23 Salary & notice formatter","F24 Resume file naming",
"F25 Queue builder","F26 Dry-run mode","F27 Fill-plan preview","F28 Local runner generator",
"F29 Auto-fill text fields (runner)","F30 Dropdown/radio/checkbox heuristics (runner)","F31 Resume upload to form (runner)",
"F32 Screenshot before submit (runner)","F33 Apply/Next/Submit click (runner)","F34 Rate-limit + random delay",
"F35 Captcha detection + pause","F36 OTP detection + pause","F37 Login-wall pause","F38 Manual-review gate",
"F39 Editable status tracker","F40 HTML/CSS/JS Kanban board","F41 Follow-up date (+7d)","F42 Notes & interview stage",
"F43 Funnel analytics","F44 Portal analytics","F45 Daily-limit counter","F46 Runner results import",
"F47 Formatted Excel export","F48 Audit log","F49 Full backup/restore","F50 Deploy-pack ZIP generator",
"F51 Fuzzy column mapping (RapidFuzz)","F52 Direct ATS apply-link builder","F53 Profile completeness gate",
"F54 Iframe + shadow-DOM form filling","F55 Label/autocomplete field mapping","F56 Custom dropdown handling",
"F57 Radio/checkbox answer rules","F58 Multi-step Next/Continue loop","F59 Popup new-tab handling",
"F60 Headless/Hybrid mode + success detection + health check"]

# ---------- Session ----------
def init():
    ss = st.session_state
    profile_defaults = {k:"" for k in ["full_name","email","phone","location","state","country","pincode",
        "linkedin","github","portfolio","current_company","current_role","experience_years","current_ctc",
        "expected_ctc","notice_period","work_authorization","authorized_to_work","willing_relocate",
        "immediate_joiner","work_mode","highest_education","resume_local_path"]}
    answer_defaults = {"why_company":"","why_role":"","strengths":"","weakness":"","about_me":"",
                       "relocation_answer":"","authorization_answer":""}
    ss["profile"] = {**profile_defaults, **(ss.get("profile") or {})}
    ss["answers"] = {**answer_defaults, **(ss.get("answers") or {})}
    if "jobs" not in ss or not isinstance(ss.jobs, pd.DataFrame):
        ss["jobs"] = pd.DataFrame(columns=COLS)
    for c in COLS:
        if c not in ss.jobs.columns: ss.jobs[c] = ""
    ss.jobs = ss.jobs[COLS]
    ss.setdefault("resume_text",""); ss.setdefault("resume_name",""); ss.setdefault("documents",[])
    ss.setdefault("audit",[]); ss.setdefault("blacklist","")
    ss.setdefault("processed_files",[]); ss.setdefault("import_report",{})
init()

def audit(action):  # F48
    st.session_state.audit.append({"time":datetime.now().strftime("%Y-%m-%d %H:%M:%S"),"action":action})

# ---------- Helpers ----------
def norm_url(u):  # F03
    u=str(u or "").strip()
    if not u or u.lower()=="nan": return ""
    if not u.startswith(("http://","https://")): u="https://"+u
    return u

def portal_of(u):  # F05
    h=urlparse(u).netloc.lower()
    for k,v in [("linkedin","LinkedIn"),("indeed","Indeed"),("naukri","Naukri"),("greenhouse","Greenhouse"),
                ("lever.co","Lever"),("workday","Workday"),("ashbyhq","Ashby"),("smartrecruiters","SmartRecruiters"),
                ("foundit","Foundit"),("shine","Shine"),("wellfound","Wellfound"),("instahyre","Instahyre")]:
        if k in h: return v
    return "Company Site" if h else "Unknown"

SYN={"company":["company","company name","organisation","organization","employer"],
"role":["role","title","job title","position","designation"],"link":["link","url","job link","job url","posting link"],
"location":["location","city","place"],"salary":["salary","ctc","package","pay"],
"deadline":["deadline","last date","apply by","closing date"],"jd":["jd","description","job description","details"],
"recruiter_email":["recruiter email","email","hr email"],"priority":["priority","preference"],
"status":["status","stage"],"notes":["notes","note","remarks"],
"apply_link":["apply link","application link","direct apply link","direct link"]}

def _norm_col(c):
    return re.sub(r"[^a-z0-9]+", " ", str(c).strip().lower()).strip()

def map_columns(df):  # F02 F51
    if df is None or len(df.columns) == 0:
        return pd.DataFrame(columns=COLS)
    out = pd.DataFrame(index=range(len(df))); used = set()
    for target in ["apply_link"] + [c for c in COLS if c != "apply_link"]:
        syns = [_norm_col(s) for s in SYN.get(target, [target])]
        exact, fuzzy = [], []
        for pos, col in enumerate(df.columns):
            if pos in used: continue
            nc = _norm_col(col)
            if nc in syns: exact.append(pos)
            elif fuzz is not None and max([fuzz.ratio(nc, s) for s in syns] or [0]) >= 90: fuzzy.append(pos)
        series = pd.Series([""] * len(df), dtype=object)
        for pos in (exact or fuzzy):
            vals = df.iloc[:, pos].fillna("").astype(str).str.strip().replace({"nan":"","None":"","NaT":""})
            series = series.where(series != "", vals.values); used.add(pos)
        out[target] = series.values
    return out[COLS].fillna("").astype(str)

def enrich(df):  # F04-F08 F17 F52
    df = df.copy()
    for c in COLS:
        if c not in df.columns: df[c] = ""
    df = df[COLS].fillna("").astype(str)
    for c in COLS:
        df[c] = df[c].str.strip().replace({"nan":"","None":"","NaT":""})
    df["link"] = df["link"].apply(norm_url)
    df = df[df["link"].apply(lambda u: "." in urlparse(u).netloc)]
    df["apply_link"] = [norm_url(a) if a else direct_apply_url(l) for a, l in zip(df["apply_link"], df["link"])]
    df = df.drop_duplicates(subset=["link"], keep="first")
    key = (df["company"].str.lower().str.replace(r"[^a-z0-9]", "", regex=True) + "|" +
           df["role"].str.lower().str.replace(r"[^a-z0-9]", "", regex=True))
    df = df[~((key != "|") & key.duplicated(keep="first"))]
    bl = [x.strip().lower() for x in st.session_state.blacklist.split(",") if x.strip()]
    if bl: df = df[~df["company"].str.lower().isin(bl)]
    df["portal"] = df["link"].apply(portal_of)
    def urgency(d):
        try:
            days = (pd.to_datetime(d, dayfirst=True).date() - date.today()).days
            return "🔴 Overdue" if days < 0 else "🟠 ≤3 days" if days <= 3 else "🟡 ≤7 days" if days <= 7 else "🟢 Open"
        except Exception: return "⚪ No date"
    df["urgency"] = df["deadline"].apply(urgency)
    skills = extract_skills(st.session_state.resume_text)
    def score(r):
        s = 40
        if "≤3" in r["urgency"] or "Overdue" in r["urgency"]: s += 25
        elif "≤7" in r["urgency"]: s += 15
        if str(r["priority"]).lower() in ["high","1","p1"]: s += 25
        elif str(r["priority"]).lower() in ["medium","2","p2"]: s += 10
        if r["recruiter_email"]: s += 10
        return int(min(s, 100))
    df["priority_score"] = df.apply(score, axis=1) if len(df) else []
    df["ats_score"] = [ats_score(skills, j)[0] if j else 0 for j in df["jd"]]
    valid = ["Pending","Queued","Applied","Interview","Offer","Rejected","Skipped","Needs Manual","Filled"]
    df["status"] = df["status"].apply(lambda s: s.title() if s.title() in valid else "Pending")
    return df.reset_index(drop=True)

def extract_skills(text):  # F12
    t=(text or "").lower(); return [s for s in SKILLS if s in t]

def ats_score(my_skills,jd):  # F17 F18
    jd_skills=extract_skills(jd)
    if not jd_skills: return 0,[]
    hit=[s for s in jd_skills if s in my_skills]
    return round(100*len(hit)/len(jd_skills)), [s for s in jd_skills if s not in my_skills]


def direct_apply_url(url):  # F52
    u = norm_url(url)
    if not u: return u
    from urllib.parse import urlunparse
    p = urlparse(u); host, path = p.netloc.lower(), p.path.rstrip("/")
    if "lever.co" in host and not path.endswith("/apply"): path += "/apply"
    elif "ashbyhq.com" in host and not path.endswith("/application"): path += "/application"
    elif "workable.com" in host and "/j/" in path and not path.endswith("/apply"): path += "/apply"
    elif "greenhouse.io" in host: return urlunparse(p._replace(fragment="app"))
    return urlunparse(p._replace(path=path))

HEADLESS_OK = {"Greenhouse","Lever","Ashby","Workable","SmartRecruiters"}
VISIBLE_ONLY = {"LinkedIn","Naukri","Indeed","Workday","Foundit","Shine","Wellfound","Instahyre"}

def headless_analysis_row(r):  # F60
    portal = r.get("portal","")
    if portal in HEADLESS_OK:
        mode, risk, reason = "Headless possible", "Low-Medium", "Direct ATS form, usually no login. Captcha can still appear, then Needs Manual or visible fallback in hybrid."
    elif portal in VISIBLE_ONLY:
        mode, risk, reason = "Visible only", "High", "Needs your logged-in session; OTP, captcha and multi-step screens are common."
    else:
        mode, risk, reason = "Hybrid try", "Unknown", "Company site unknown; visible unless classified direct ATS."
    return {"Company":r.get("company",""),"Role":r.get("role",""),"Portal":portal,
            "Recommended mode":mode,"Blocker risk":risk,"Reason":reason,"Apply link":r.get("apply_link","")}

def profile_completeness(p):  # F53
    required = ["full_name","email","phone","location","linkedin","current_role",
                "experience_years","expected_ctc","notice_period","resume_local_path"]
    missing = [k for k in required if not str(p.get(k,"")).strip()]
    return round(100*(len(required)-len(missing))/len(required)), missing

def validate_profile(p):
    errors = []
    if p.get("email") and not re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", p["email"]):
        errors.append("Email format looks invalid")
    if p.get("phone") and len(re.sub(r"\D","",p["phone"])) < 10:
        errors.append("Phone should have at least 10 digits")
    if p.get("linkedin") and "linkedin.com" not in p["linkedin"]:
        errors.append("LinkedIn field does not contain linkedin.com")
    return errors

def chart_counts(series, title):
    counts = series.value_counts()
    try:
        import plotly.express as px
        st.plotly_chart(px.bar(x=counts.index.astype(str), y=counts.values,
                        labels={"x":title,"y":"Jobs"}), use_container_width=True)
    except Exception:
        st.bar_chart(counts)

def resume_text_from(upload):  # F11
    name=upload.name.lower(); data=upload.read()
    if name.endswith(".pdf"):
        try:
            try:
                from pypdf import PdfReader
            except Exception:
                from PyPDF2 import PdfReader
            return "\n".join((p.extract_text() or "") for p in PdfReader(io.BytesIO(data)).pages)
        except Exception as e: return f"[Could not extract PDF text: {e}]"
    if name.endswith(".docx"):
        try:
            import docx
            return "\n".join(p.text for p in docx.Document(io.BytesIO(data)).paragraphs)
        except Exception as e: return f"[Could not extract DOCX text: {e}]"
    return data.decode("utf-8",errors="ignore")

def cover_letter(p,r):  # F19
    return (f"Dear Hiring Team at {r['company']},\n\nI am applying for the {r['role']} role"
    f"{' in '+r['location'] if r['location'] else ''}. With {p['experience_years'] or 'relevant'} years of experience "
    f"as {p['current_role'] or 'a professional'}, I bring strengths in "
    f"{', '.join(extract_skills(st.session_state.resume_text)[:6]) or 'my core domain'}.\n\n"
    f"{st.session_state.answers.get('why_company') or 'Your organisation’s work aligns closely with my career goals.'}\n\n"
    f"I would welcome an interview. My notice period is {p['notice_period'] or 'negotiable'}.\n\n"
    f"Regards,\n{p['full_name']}\n{p['phone']} | {p['email']}\n{p['linkedin']}")

def fill_plan(p):  # F27
    rows=[("Full name / First+Last name",p["full_name"]),("Email",p["email"]),("Phone / Mobile",p["phone"]),
    ("Location / City",p["location"]),("LinkedIn URL",p["linkedin"]),("GitHub URL",p["github"]),
    ("Portfolio / Website",p["portfolio"]),("Current company",p["current_company"]),
    ("Current role / Title",p["current_role"]),("Years of experience",p["experience_years"]),
    ("Current CTC",p["current_ctc"]),("Expected CTC",p["expected_ctc"]),("Notice period",p["notice_period"]),
    ("Work authorization",p["work_authorization"]),("Education",p["highest_education"]),
    ("Resume file input",p["resume_local_path"] or "⚠ Set local resume path"),
    ("Cover letter textarea","Generated per job (F19)"),("Why company / Why role","Answer bank (F13/F22)"),
    ("⛔ NEVER auto-filled",", ".join(SENSITIVE))]
    return pd.DataFrame(rows,columns=["Form field detected by","Value filled"])

def kanban_html(df):  # F40 HTML/CSS/JS inside Python
    stages=["Pending","Queued","Filled","Needs Manual","Applied","Interview","Offer","Rejected","Skipped"]
    cards=""
    for _,r in df.iterrows():
        status = r['status'] if r['status'] in stages else "Pending"
        cards+=f"""<div class="job" data-s="{html_lib.escape(status, quote=True)}" data-t="{html_lib.escape((str(r['company'])+' '+str(r['role'])).lower(), quote=True)}">
        <b>{html_lib.escape(str(r['company']))}</b><br>{html_lib.escape(str(r['role']))}<br><span>{html_lib.escape(str(r['portal']))} · {html_lib.escape(str(r['urgency']))} · Score {html_lib.escape(str(r['priority_score']))}</span><br>
        <a href="{html_lib.escape(str(r['apply_link'] or r['link']), quote=True)}" target="_blank">Open job ↗</a></div>"""
    cols="".join(f'<div class="col"><h4>{s} (<span id="c-{s}">0</span>)</h4><div id="col-{s}"></div></div>' for s in stages)
    st_html(f"""
    <style>body{{font-family:Arial}}input{{width:100%;padding:10px;border:1px solid #ccc;border-radius:8px}}
    .board{{display:flex;gap:10px;overflow-x:auto;margin-top:10px}}.col{{min-width:210px;background:#f4f7f6;border-radius:12px;padding:10px}}
    .job{{background:#fff;border:1px solid #dde5e1;border-radius:10px;padding:10px;margin:8px 0;font-size:13px}}
    .job span{{color:#667}}a{{color:#0b6e5d}}</style>
    <input id="q" placeholder="🔎 Search company or role (JS filter)..." oninput="filt()">
    <div class="board">{cols}</div><div id="pool" style="display:none">{cards}</div>
    <script>
    document.querySelectorAll('.job').forEach(j=>{{let s=j.dataset.s;let t=document.getElementById('col-'+s)||document.getElementById('col-Pending');t.appendChild(j);}});
    function counts(){{["Pending","Queued","Filled","Needs Manual","Applied","Interview","Offer","Rejected","Skipped"].forEach(s=>{{
      document.getElementById('c-'+s).innerText=document.querySelectorAll('#col-'+s+' .job:not([style*="none"])').length;}});}}
    function filt(){{let q=document.getElementById('q').value.toLowerCase();
      document.querySelectorAll('.job').forEach(j=>j.style.display=j.dataset.t.includes(q)?'block':'none');counts();}}
    counts();
    </script>""",height=430,scrolling=True)

def runner_code():  # v2 local agent, generated runner.py
    return (
        '"""\nrunner.py v2 - Local Playwright job application runner\nModes:\n  visible : browser open'
        's, user solves login/captcha/OTP, manual review (recommended)\n  headless: no browser windo'
        'w. Only sensible for direct ATS forms (Greenhouse/Lever/Ashby).\n            If login/captc'
        'ha/OTP/validation appears, job is marked Needs Manual. No bypass.\n  hybrid  : headless fir'
        'st for eligible direct ATS jobs, visible fallback if blocked.\n            Login portals (L'
        'inkedIn/Naukri/Indeed/Workday) always run visible.\n\nSetup: pip install playwright rapidfuz'
        'z && playwright install chromium\nRun:   python runner.py        (queue.json must be in sam'
        'e folder)\n"""\nimport csv, json, os, random, re, sys, time\nfrom datetime import datetime\nfr'
        'om urllib.parse import urlparse, urlunparse\n\nSENSITIVE = ["password", "otp", "one-time", "'
        'captcha", "aadhaar", "aadhar",\n             "pan card", "bank", "account number", "cvv", "'
        'date of birth"]\nHEADLESS_OK = {"Greenhouse", "Lever", "Ashby", "Workable", "SmartRecruiter'
        's"}\nVISIBLE_ONLY = {"LinkedIn", "Naukri", "Indeed", "Workday", "Foundit", "Shine",\n       '
        '         "Wellfound", "Instahyre"}\n\nclass NeedsManual(Exception):\n    pass\n\ndef log(msg):\n'
        '    line = f"[{datetime.now():%H:%M:%S}] {msg}"\n    print(line, flush=True)\n    try:\n     '
        '   with open("runner.log", "a", encoding="utf-8") as f:\n            f.write(line + "\\n")\n '
        '   except Exception:\n        pass\n\ndef direct_apply_url(url):\n    """Legitimate direct app'
        'lication-form URL for known ATS platforms."""\n    u = (url or "").strip()\n    if not u:\n  '
        '      return u\n    p = urlparse(u)\n    host, path = p.netloc.lower(), p.path.rstrip("/")\n '
        '   if "lever.co" in host and not path.endswith("/apply"):\n        path += "/apply"\n    eli'
        'f "ashbyhq.com" in host and not path.endswith("/application"):\n        path += "/applicati'
        'on"\n    elif "workable.com" in host and "/j/" in path and not path.endswith("/apply"):\n   '
        '     path += "/apply"\n    elif "greenhouse.io" in host:\n        return urlunparse(p._repla'
        'ce(fragment="app"))\n    return urlunparse(p._replace(path=path))\n\ndef headless_eligible(jo'
        'b):\n    portal = job.get("portal", "")\n    if portal in HEADLESS_OK:\n        return True, '
        'f"{portal} direct form, usually no login"\n    if portal in VISIBLE_ONLY:\n        return Fa'
        'lse, f"{portal} needs your logged-in session"\n    return False, "Unknown company site, vis'
        'ible is safer"\n\ndef sanitize(name):\n    return re.sub(r"[^A-Za-z0-9_-]+", "_", str(name))['
        ':40].strip("_") or "job"\n\ndef build_rules(P, A):\n    first = (P.get("full_name", "").split'
        '(" ") or [""])[0]\n    last = " ".join(P.get("full_name", "").split(" ")[1:])\n    return [\n'
        '        (["first name", "given name"], first),\n        (["last name", "surname", "family n'
        'ame"], last),\n        (["full name", "your name", "candidate name", "name"], P.get("full_n'
        'ame", "")),\n        (["email"], P.get("email", "")),\n        (["phone", "mobile", "contact'
        ' number", "whatsapp"], P.get("phone", "")),\n        (["linkedin"], P.get("linkedin", "")),'
        '\n        (["github"], P.get("github", "")),\n        (["portfolio", "website", "personal si'
        'te"], P.get("portfolio", "")),\n        (["current company", "present employer", "employer"'
        '], P.get("current_company", "")),\n        (["current role", "current title", "designation"'
        ', "job title"], P.get("current_role", "")),\n        (["years of experience", "total experi'
        'ence", "experience"], P.get("experience_years", "")),\n        (["current ctc", "current sa'
        'lary", "present ctc"], P.get("current_ctc", "")),\n        (["expected ctc", "expected sala'
        'ry"], P.get("expected_ctc", "")),\n        (["notice period", "notice", "joining time"], P.'
        'get("notice_period", "")),\n        (["current location", "location", "city"], P.get("locat'
        'ion", "")),\n        (["state"], P.get("state", "")), (["country"], P.get("country", "")),\n'
        '        (["pincode", "pin code", "postal", "zip"], P.get("pincode", "")),\n        (["educa'
        'tion", "qualification", "degree"], P.get("highest_education", "")),\n        (["work author'
        'ization", "authorised to work", "authorized to work"],\n         P.get("work_authorization"'
        ', "") or A.get("authorization_answer", "")),\n        (["relocate", "relocation"], A.get("r'
        'elocation_answer", "") or P.get("willing_relocate", "")),\n        (["why do you want", "wh'
        'y us", "why company", "why join"], A.get("why_company", "")),\n        (["why this role", "'
        'why role", "why are you interested"], A.get("why_role", "")),\n        (["strength"], A.get'
        '("strengths", "")),\n        (["weakness", "area of improvement"], A.get("weakness", "")),\n'
        '        (["about yourself", "summary", "cover letter", "additional information"], A.get("a'
        'bout_me", "")),\n    ]\n\ndef match_value(label, rules):\n    lab = " " + (label or "").lower('
        ') + " "\n    if any(s in lab for s in SENSITIVE):\n        return None\n    # longest keyword'
        " first so 'first name' beats 'name'\n    best, best_len = None, 0\n    for keys, val in rule"
        's:\n        if not val:\n            continue\n        for k in keys:\n            if k in lab'
        ' and len(k) > best_len:\n                best, best_len = val, len(k)\n    return best\n\ndef '
        'element_label(el):\n    try:\n        return el.evaluate("""e => {\n          const bits = [e'
        ".name, e.id, e.placeholder, e.title, e.type,\n                        e.getAttribute('aria-"
        "label'), e.getAttribute('autocomplete')];\n          if (e.id) { const l = document.querySe"
        'lector(`label[for="${CSS.escape(e.id)}"]`);\n                      if (l) bits.push(l.inner'
        "Text); }\n          const lb = e.getAttribute('aria-labelledby');\n          if (lb) lb.spli"
        "t(' ').forEach(id => { const n = document.getElementById(id);\n                            "
        "                   if (n) bits.push(n.innerText); });\n          const wrap = e.closest('la"
        "bel'); if (wrap) bits.push(wrap.innerText);\n          const fs = e.closest('fieldset');\n  "
        "        if (fs) { const lg = fs.querySelector('legend'); if (lg) bits.push(lg.innerText); "
        '}\n          return bits.filter(Boolean).join(\' \').toLowerCase();\n        }""")\n    except '
        'Exception:\n        try:\n            return " ".join(str(el.get_attribute(a) or "") for a i'
        'n\n                            ["name", "id", "placeholder", "aria-label", "autocomplete", '
        '"type"]).lower()\n        except Exception:\n            return ""\n\ndef usable(el):\n    try:'
        '\n        return el.is_visible() and el.is_enabled()\n    except Exception:\n        return F'
        'alse\n\ndef numeric_only(v):\n    m = re.search(r"[\\d.]+", str(v).replace(",", ""))\n    retur'
        'n m.group(0) if m else str(v)\n\ndef fill_element(el, value):\n    typ = (el.get_attribute("t'
        'ype") or "").lower()\n    if typ == "number":\n        value = numeric_only(value)\n    el.sc'
        'roll_into_view_if_needed(timeout=3000)\n    try:\n        el.fill(str(value), timeout=4000)\n'
        '    except Exception:\n        el.click(timeout=3000)\n        el.press_sequentially(str(val'
        'ue), delay=25)\n    try:  # React/Angular controlled inputs need real events\n        el.eva'
        'luate("""e => { e.dispatchEvent(new Event(\'input\', {bubbles:true}));\n                     '
        "         e.dispatchEvent(new Event('change', {bubbles:true}));\n                           "
        '   e.dispatchEvent(new Event(\'blur\', {bubbles:true})); }""")\n    except Exception:\n       '
        ' pass\n\ndef option_match(options, value):\n    v = str(value).strip().lower()\n    for i, o i'
        'n enumerate(options):\n        if o.strip().lower() == v:\n            return i\n    for i, o'
        ' in enumerate(options):\n        if v and (v in o.strip().lower() or o.strip().lower() in v'
        '):\n            return i\n    return None\n\ndef fill_root(root, P, A, rules, stats):\n    # te'
        'xt-like inputs + textareas (Playwright locators pierce shadow DOM)\n    for el in root.loca'
        'tor("input, textarea").all():\n        try:\n            if not usable(el):\n                '
        'continue\n            typ = (el.get_attribute("type") or "text").lower()\n            lab = '
        'element_label(el)\n            if typ in ["hidden", "submit", "button", "image", "reset"]:\n'
        '                continue\n            if any(s in lab for s in SENSITIVE):\n                '
        'continue\n            if typ == "file":\n                rp = P.get("resume_local_path", "")'
        '\n                if rp and os.path.exists(rp):\n                    el.set_input_files(rp)\n'
        '                    stats["resume"] += 1\n                continue\n            if typ in ["'
        'checkbox", "radio"]:\n                handle_choice(el, lab, P, stats)\n                cont'
        'inue\n            if el.input_value(timeout=1000).strip():\n                continue  # neve'
        'r overwrite prefilled data\n            val = match_value(lab, rules)\n            if val:\n '
        '               fill_element(el, val)\n                stats["filled"] += 1\n        except E'
        'xception:\n            stats["errors"] += 1\n    # native dropdowns\n    for sel in root.loca'
        'tor("select").all():\n        try:\n            if not usable(sel):\n                continue'
        '\n            val = match_value(element_label(sel), rules)\n            if not val:\n        '
        '        continue\n            opts = sel.evaluate("e => Array.from(e.options).map(o => o.te'
        'xt)")\n            idx = option_match(opts, val)\n            if idx is not None and idx > 0'
        ':\n                sel.select_option(index=idx)\n                stats["filled"] += 1\n      '
        '  except Exception:\n            stats["errors"] += 1\n    # custom dropdowns (conservative:'
        ' combobox role only)\n    for box in root.locator("[role=\'combobox\']").all():\n        try:\n'
        '            if not usable(box):\n                continue\n            val = match_value(ele'
        'ment_label(box), rules)\n            if not val:\n                continue\n            box.c'
        'lick(timeout=3000)\n            root.page.wait_for_timeout(700) if hasattr(root, "page") el'
        'se None\n            opts = root.locator("[role=\'option\']").all()\n            texts = [(o.i'
        'nner_text(timeout=1000) if usable(o) else "") for o in opts]\n            idx = option_matc'
        'h(texts, val)\n            if idx is not None:\n                opts[idx].click(timeout=3000'
        ')\n                stats["filled"] += 1\n            else:\n                root.keyboard.pre'
        'ss("Escape") if hasattr(root, "keyboard") else None\n        except Exception:\n            '
        'stats["errors"] += 1\n\ndef handle_choice(el, lab, P, stats):\n    """Radio/checkbox rules. D'
        'emographic questions are always skipped."""\n    if any(x in lab for x in ["gender", "race"'
        ', "ethnicity", "veteran", "disability", "religion"]):\n        return\n    want = None\n    i'
        'f any(x in lab for x in ["agree", "consent", "privacy", "terms"]):\n        want = "yes"\n  '
        '  elif "relocat" in lab:\n        want = str(P.get("willing_relocate", "")).lower()\n    eli'
        'f any(x in lab for x in ["authorised", "authorized", "eligible to work", "work permit"]):\n'
        '        want = str(P.get("authorized_to_work", "")).lower()\n    elif "immediate" in lab:\n '
        '       want = str(P.get("immediate_joiner", "")).lower()\n    if want in ["yes", "true"] an'
        'd "yes" in lab:\n        el.check(timeout=3000); stats["filled"] += 1\n    elif want in ["no'
        '", "false"] and re.search(r"\\bno\\b", lab):\n        el.check(timeout=3000); stats["filled"]'
        ' += 1\n    elif want == "yes" and (el.get_attribute("type") or "") == "checkbox":\n        e'
        'l.check(timeout=3000); stats["filled"] += 1\n\ndef page_text(page):\n    try:\n        return '
        'page.inner_text("body", timeout=4000).lower()\n    except Exception:\n        return ""\n\ndef'
        ' detect_blocker(page):\n    """Returns \'captcha\' / \'otp\' / \'login\' / None. Detection only, '
        'never bypass."""\n    try:\n        for fr in page.frames:\n            u = (fr.url or "").lo'
        'wer()\n            if any(x in u for x in ["recaptcha", "hcaptcha", "turnstile", "captcha"]'
        '):\n                return "captcha"\n    except Exception:\n        pass\n    txt = page_text'
        '(page)\n    if any(x in txt for x in ["verify you are human", "i am not a robot",\n         '
        '                     "complete the captcha", "security check"]):\n        return "captcha"\n'
        '    try:\n        if page.locator("input[autocomplete=\'one-time-code\']").count() > 0:\n     '
        '       return "otp"\n        pw = page.locator("input[type=\'password\']")\n        if pw.coun'
        't() > 0 and pw.first.is_visible():\n            return "login"\n    except Exception:\n      '
        '  pass\n    if any(x in txt for x in ["enter otp", "one-time password", "verification code '
        'sent"]):\n        return "otp"\n    if "/login" in page.url.lower() or "signin" in page.url.'
        'lower():\n        return "login"\n    return None\n\ndef handle_blocker(page, headless):\n    b'
        ' = detect_blocker(page)\n    if not b:\n        return\n    if headless:\n        raise NeedsM'
        'anual(f"{b} needs a human, headless cannot continue")\n    prompts = {"captcha": "CAPTCHA: '
        'solve it in the browser, then press Enter here...",\n               "otp": "OTP: enter it i'
        'n the browser, then press Enter here...",\n               "login": "LOGIN: login in the bro'
        'wser, then press Enter here..."}\n    input(f"\\n>>> {prompts[b]}")\n\ndef click_by_text(page,'
        ' texts, timeout=1200):\n    for t in texts:\n        for role in ["button", "link"]:\n       '
        '     try:\n                loc = page.get_by_role(role, name=re.compile(rf"^{re.escape(t)}$'
        '", re.I)).first\n                if loc.is_visible(timeout=timeout):\n                    lo'
        'c.click(timeout=4000)\n                    return t\n            except Exception:\n         '
        '       continue\n    return None\n\ndef screenshot(page, name):\n    os.makedirs("screenshots"'
        ', exist_ok=True)\n    path = f"screenshots/{sanitize(name)}.png"\n    try:\n        page.scre'
        'enshot(path=path, full_page=True)\n    except Exception:\n        try:\n            page.scre'
        'enshot(path=path)\n        except Exception:\n            return ""\n    return path\n\ndef pro'
        'cess(page, ctx, job, P, A, S, headless):\n    rules = build_rules(P, A)\n    stats = {"fille'
        'd": 0, "resume": 0, "errors": 0}\n    url = job.get("apply_link") or direct_apply_url(job["'
        'link"])\n    try:\n        page.goto(url, timeout=60000, wait_until="domcontentloaded")\n    '
        'except Exception:\n        page.goto(job["link"], timeout=60000, wait_until="domcontentload'
        'ed")\n    page.wait_for_timeout(2500)\n    handle_blocker(page, headless)\n    # Apply button'
        ', with new-tab handling\n    before = len(ctx.pages)\n    if click_by_text(page, ["Apply Now'
        '", "Easy Apply", "Apply", "Start Application",\n                            "Apply for this'
        ' job"]):\n        page.wait_for_timeout(2500)\n        if len(ctx.pages) > before:\n         '
        '   page = ctx.pages[-1]\n            page.wait_for_timeout(1500)\n        handle_blocker(pag'
        'e, headless)\n    # Multi-step fill loop\n    for step in range(1, int(S.get("max_steps", 6)'
        ') + 1):\n        for root in [page] + [f for f in page.frames if f != page.main_frame]:\n   '
        '         try:\n                fill_root(root, P, A, rules, stats)\n            except Excep'
        'tion:\n                stats["errors"] += 1\n        handle_blocker(page, headless)\n        '
        'shot = screenshot(page, f"{job[\'company\']}_{job[\'role\']}_step{step}")\n        log(f"  step'
        ' {step}: filled={stats[\'filled\']} resume={stats[\'resume\']} "\n            f"errors={stats[\''
        'errors\']} shot={shot}")\n        nxt = None\n        for t in ["Next", "Continue", "Save and'
        ' Continue", "Save & Continue"]:\n            try:\n                loc = page.get_by_role("b'
        'utton", name=re.compile(rf"^{re.escape(t)}$", re.I)).first\n                if loc.is_visib'
        'le(timeout=700):\n                    nxt = loc\n                    break\n            excep'
        't Exception:\n                continue\n        if nxt is None:\n            break\n        if'
        ' S.get("dry_run"):\n            if headless:\n                return "Filled", f"dry-run hea'
        'dless, stopped at step {step}, {stats}"\n            input(">>> DRY RUN: filled, not submit'
        'ting. Press Enter to finish this job...")\n            return "Filled", f"dry-run visible, '
        'step {step}, {stats}"\n        if not S.get("auto_next", True):\n            break\n        n'
        'xt.click(timeout=4000)\n        page.wait_for_timeout(2500)\n        handle_blocker(page, he'
        'adless)\n        if any(x in page_text(page) for x in ["is required", "please fill", "inval'
        'id"]):\n            if headless:\n                raise NeedsManual("validation error on mul'
        'ti-step form")\n            input(">>> Validation message shown. Fix highlighted fields, th'
        'en press Enter...")\n    if S.get("dry_run"):\n        if not headless:\n            input(">'
        '>> DRY RUN: review filled form, then press Enter...")\n        return "Filled", f"dry-run, '
        '{stats}"\n    if S.get("manual_review", True):\n        if headless:\n            return "Fil'
        'led", f"headless filled, manual review pending, {stats}"\n        ans = input(">>> Review f'
        'orm. Type SUBMIT to auto-click submit, "\n                    "or press Enter after submitt'
        'ing yourself: ")\n        if ans.strip().upper() != "SUBMIT":\n            return "Applied",'
        ' f"manual submit confirmed by user, {stats}"\n    if not S.get("submit_enabled"):\n        i'
        'f headless:\n            return "Filled", f"submit disabled in settings, {stats}"\n        i'
        'nput(">>> Auto-submit is OFF. Submit yourself if correct, then press Enter...")\n        re'
        'turn "Applied", f"manual submit, {stats}"\n    clicked = click_by_text(page, ["Submit Appli'
        'cation", "Send Application",\n                                   "Submit", "Apply"], timeou'
        't=1500)\n    if not clicked:\n        if headless:\n            raise NeedsManual("submit but'
        'ton not found")\n        input(">>> Submit button not found. Submit yourself, then press En'
        'ter...")\n        return "Applied", f"manual submit, {stats}"\n    page.wait_for_timeout(350'
        '0)\n    handle_blocker(page, headless)\n    txt = page_text(page)\n    if any(x in txt for x '
        'in ["application submitted", "thank you for applying",\n                              "succ'
        'essfully applied", "application received",\n                              "we have received'
        ' your application"]):\n        return "Applied", f"success message detected, {stats}"\n    i'
        'f any(x in txt for x in ["is required", "please fill", "invalid", "error"]):\n        if he'
        'adless:\n            raise NeedsManual("validation error after submit click")\n        input'
        '(">>> Possible validation error. Fix and submit, then press Enter...")\n        return "App'
        'lied", f"user confirmed after validation, {stats}"\n    return "Applied", f"submit clicked,'
        ' no success text found, verify manually, {stats}"\n\ndef attempt(pw, job, P, A, S, headless)'
        ':\n    ctx = pw.chromium.launch_persistent_context(\n        "browser_profile", headless=hea'
        'dless, slow_mo=0 if headless else 100,\n        viewport={"width": 1366, "height": 900})\n  '
        '  try:\n        page = ctx.pages[0] if ctx.pages else ctx.new_page()\n        return process'
        '(page, ctx, job, P, A, S, headless)\n    finally:\n        try:\n            ctx.close()\n    '
        '    except Exception:\n            pass\n\ndef save_results(results):\n    if not results:\n   '
        '     return\n    with open("results.csv.tmp", "w", newline="", encoding="utf-8") as f:\n    '
        '    w = csv.DictWriter(f, fieldnames=list(results[0].keys()))\n        w.writeheader(); w.w'
        'riterows(results)\n    os.replace("results.csv.tmp", "results.csv")\n\ndef main():\n    if not'
        ' os.path.exists("queue.json"):\n        print("ERROR: queue.json not found. Download it fro'
        'm Streamlit Screen 4 "\n              "and keep it in this same folder.")\n        sys.exit('
        '1)\n    Q = json.load(open("queue.json", encoding="utf-8"))\n    P, A, S = Q.get("profile", '
        '{}), Q.get("answers", {}), Q.get("settings", {})\n    jobs = Q.get("jobs", [])\n    mode = s'
        'tr(S.get("browser_mode", "visible")).lower()\n    if mode not in ["visible", "headless", "h'
        'ybrid"]:\n        mode = "visible"\n    if not P.get("full_name") or not P.get("email"):\n   '
        '     print("ERROR: profile name/email missing in queue.json. Fill Screen 2 first.")\n      '
        '  sys.exit(1)\n    rp = P.get("resume_local_path", "")\n    if rp and not os.path.exists(rp)'
        ':\n        print(f"WARNING: resume not found at \'{rp}\'. Forms will fill without resume uplo'
        'ad.")\n        if mode == "visible":\n            input("Press Enter to continue anyway, or '
        'Ctrl+C to stop and fix path...")\n    daily = int(S.get("daily_limit", 20))\n    jobs = jobs'
        '[:daily]\n    log(f"Mode={mode} jobs={len(jobs)} dry_run={S.get(\'dry_run\')} "\n        f"man'
        'ual_review={S.get(\'manual_review\')} submit={S.get(\'submit_enabled\')}")\n    if mode == "hea'
        'dless" and S.get("manual_review", True):\n        log("NOTE: headless + manual review ON me'
        'ans fill only, no submit. "\n            "Use hybrid, or turn manual review OFF for trusted'
        ' direct ATS jobs.")\n    from playwright.sync_api import sync_playwright\n    results = []\n '
        '   with sync_playwright() as pw:\n        for i, job in enumerate(jobs, 1):\n            ok,'
        ' reason = headless_eligible(job)\n            log(f"[{i}/{len(jobs)}] {job.get(\'company\')} '
        '- {job.get(\'role\')} "\n                f"({job.get(\'portal\')}) headless_ok={ok} ({reason})"'
        ')\n            status, detail = "Skipped", ""\n            try:\n                if mode == "'
        'visible":\n                    status, detail = attempt(pw, job, P, A, S, headless=False)\n '
        '               elif mode == "headless":\n                    if not ok:\n                   '
        '     status, detail = "Needs Manual", f"visible only: {reason}"\n                    else:\n'
        '                        status, detail = attempt(pw, job, P, A, S, headless=True)\n        '
        '        else:  # hybrid\n                    if ok:\n                        try:\n          '
        '                  status, detail = attempt(pw, job, P, A, S, headless=True)\n              '
        '              if status == "Filled" and not S.get("dry_run"):\n                            '
        '    log("  headless filled, opening visible for review/submit...")\n                       '
        '         status, detail = attempt(pw, job, P, A, S, headless=False)\n                      '
        '  except NeedsManual as e:\n                            log(f"  headless blocked ({e}), ope'
        'ning visible...")\n                            status, detail = attempt(pw, job, P, A, S, h'
        'eadless=False)\n                    else:\n                        status, detail = attempt('
        'pw, job, P, A, S, headless=False)\n            except NeedsManual as e:\n                sta'
        'tus, detail = "Needs Manual", str(e)\n            except KeyboardInterrupt:\n               '
        ' log("Stopped by user. Saving results so far.")\n                results.append({"link": jo'
        'b["link"], "company": job.get("company", ""),\n                                "role": job.'
        'get("role", ""), "status": "Skipped",\n                                "detail": "stopped b'
        'y user",\n                                "time": datetime.now().strftime("%Y-%m-%d %H:%M:%'
        'S")})\n                save_results(results)\n                return\n            except Exce'
        'ption as e:\n                status, detail = "Skipped", f"error: {e}"\n            log(f"  '
        '-> {status}: {detail}")\n            results.append({"link": job["link"], "company": job.ge'
        't("company", ""),\n                            "role": job.get("role", ""), "status": statu'
        's,\n                            "detail": detail,\n                            "time": datet'
        'ime.now().strftime("%Y-%m-%d %H:%M:%S")})\n            save_results(results)\n            if'
        ' i < len(jobs):\n                time.sleep(random.uniform(float(S.get("delay_min", 15)),\n '
        '                                         float(S.get("delay_max", 40))))\n    log("Done. Im'
        'port results.csv in Streamlit Screen 4.")\n\nif __name__ == "__main__":\n    main()\n'
    )

# ---------- Sidebar ----------
screen=st.sidebar.radio("Screens",["1 · Upload & Map","2 · Profile Vault","3 · Match & Tailor",
"4 · Queue & Apply","4B · Apply in Browser","5 · Tracker","6 · Analytics","7 · Export & Audit","8 · Headless Analysis"])
st.sidebar.metric("Jobs loaded",len(st.session_state.jobs))
st.sidebar.metric("Applied",int((st.session_state.jobs["status"]=="Applied").sum()) if len(st.session_state.jobs) else 0)
_pct,_miss = profile_completeness(st.session_state.profile)
st.sidebar.metric("Profile completeness", f"{_pct}%")
with st.sidebar.expander("✅ 60 Features Map (v2)"):
    for f in FEATURES: st.write(f)

# ---------- 1 Upload ----------
if screen.startswith("1"):
    st.subheader("1 · Upload & Map  (F01–F08)")
    st.session_state.blacklist=st.text_input("F08 Blacklist companies (comma separated)",st.session_state.blacklist)
    up=st.file_uploader("Upload Excel / CSV of job links",type=["xlsx","xls","csv"])
    c1,c2=st.columns(2)
    if c1.button("Load demo jobs"):
        demo=pd.DataFrame([
        {"company":"ABC Fintech","role":"Accountant","link":"https://www.naukri.com/job-listings-demo","location":"Bengaluru","salary":"6 LPA","deadline":str(date.today()+timedelta(days=2)),"jd":"Excel GST TDS accounting communication","priority":"High"},
        {"company":"XYZ SaaS","role":"Finance Analyst","link":"https://boards.greenhouse.io/demo/jobs/1","location":"Remote","salary":"9 LPA","deadline":str(date.today()+timedelta(days=6)),"jd":"SQL Excel Power BI data analysis","priority":"Medium"},
        {"company":"PQR Bank","role":"Audit Associate","link":"https://www.linkedin.com/jobs/view/demo","location":"Mumbai","salary":"7 LPA","deadline":str(date.today()+timedelta(days=12)),"jd":"Audit accounting Excel","priority":"High"}])
        st.session_state.jobs=enrich(map_columns(demo)); audit("Loaded demo jobs"); st.success("Demo loaded")
    sample=pd.DataFrame(columns=["Company","Role","Link","Location","Salary","Deadline","JD","Recruiter Email","Priority","Status","Notes"])
    buf=io.BytesIO()
    with pd.ExcelWriter(buf,engine="openpyxl") as w: sample.to_excel(w,index=False)
    c2.download_button("⬇ Download Excel template",buf.getvalue(),"job_links_template.xlsx")
    if up:
        fh=hashlib.md5(up.getvalue()).hexdigest()
        if fh not in st.session_state.processed_files:
            try:
                raw=io.BytesIO(up.getvalue())
                df=pd.read_csv(raw) if up.name.lower().endswith(".csv") else pd.read_excel(raw)
                mapped=map_columns(df)
                if not mapped["link"].str.strip().any():
                    st.error("No job link column found. Rename link column to Link or URL.")
                else:
                    st.session_state.jobs=enrich(mapped)
                    st.session_state.import_report={"rows":len(df),"valid":len(st.session_state.jobs),
                        "columns":list(map(str,df.columns))}
                    audit(f"Uploaded {up.name}: {len(st.session_state.jobs)} jobs")
                    st.session_state.processed_files.append(fh)
            except Exception as e:
                st.error(f"Could not read this file: {e}")
        if st.session_state.import_report:
            st.success(f"{st.session_state.import_report.get('valid',0)} valid unique jobs from "
                       f"{st.session_state.import_report.get('rows',0)} rows. "
                       f"Columns: {st.session_state.import_report.get('columns',[])}")
    if len(st.session_state.jobs):
        st.dataframe(st.session_state.jobs,use_container_width=True)
        st.caption("F15 Eligibility: check Location / JD vs your Profile Vault before queueing. F16: password/OTP/captcha/bank fields are never auto-filled.")

# ---------- 2 Profile ----------
elif screen.startswith("2"):
    st.subheader("2 · Profile Vault  (F09–F16)")
    p=st.session_state.profile
    with st.form("profile"):
        cols=st.columns(2)
        for i,k in enumerate(p): p[k]=cols[i%2].text_input(k.replace("_"," ").title(),p[k])
        if st.form_submit_button("💾 Save profile"):
            st.session_state.profile=p; audit("Profile saved"); st.success("Saved for this session. Export JSON below to reuse.")
    _pct,_miss=profile_completeness(p); _errs=validate_profile(p)
    st.progress(_pct/100, text=f"F53 Profile completeness {_pct}%")
    if _miss: st.warning("Missing for auto-fill: "+", ".join(_miss))
    for _e in _errs: st.error(_e)
    c1,c2=st.columns(2)
    c1.download_button("⬇ F10 Export profile JSON",json.dumps({"profile":p,"answers":st.session_state.answers},indent=2),"profile.json")
    imp=c2.file_uploader("F10 Import profile JSON",type=["json"])
    if imp:
        fh=hashlib.md5(imp.getvalue()).hexdigest()
        if fh not in st.session_state.processed_files:
            try:
                d=json.loads(imp.getvalue().decode("utf-8"))
                st.session_state.profile.update(d.get("profile",{}))
                st.session_state.answers.update(d.get("answers",{}))
                st.session_state.processed_files.append(fh); st.success("Profile imported."); st.rerun()
            except Exception as e: st.error(f"Invalid profile JSON: {e}")
    ru=st.file_uploader("F11 Upload resume (PDF/DOCX/TXT)",type=["pdf","docx","txt"])
    if ru:
        fh=hashlib.md5(ru.getvalue()).hexdigest()
        if fh not in st.session_state.processed_files:
            ru.seek(0)
            st.session_state.resume_text=resume_text_from(ru); st.session_state.resume_name=ru.name
            st.session_state.processed_files.append(fh); audit("Resume uploaded")
            if len(st.session_state.jobs): st.session_state.jobs=enrich(st.session_state.jobs)
    if st.session_state.resume_text:
        st.write("**F12 Skills found:**",", ".join(extract_skills(st.session_state.resume_text)) or "None from keyword list")
        with st.expander("Extracted resume text"): st.text(st.session_state.resume_text[:6000])
    docs=st.file_uploader("F14 Document vault (names only stored in session)",accept_multiple_files=True)
    if docs: st.session_state.documents=[d.name for d in docs]
    st.write("Documents:",st.session_state.documents)
    st.subheader("F13 Answer Bank")
    for k in st.session_state.answers:
        st.session_state.answers[k]=st.text_area(k.replace("_"," ").title(),st.session_state.answers[k],height=80)

# ---------- 3 Match ----------
elif screen.startswith("3"):
    st.subheader("3 · Match & Tailor  (F17–F24)")
    df=st.session_state.jobs
    if df.empty: st.info("Upload jobs in Screen 1 first.")
    else:
        idx=st.selectbox("Select job",df.index,format_func=lambda i:f"{df.loc[i,'company']} — {df.loc[i,'role']}")
        r=df.loc[idx]; my=extract_skills(st.session_state.resume_text); score,missing=ats_score(my,r["jd"])
        a,b,c=st.columns(3); a.metric("F17 ATS score",f"{score}%"); b.metric("Priority",r["priority_score"]); c.metric("Portal",r["portal"])
        st.write("**F18 Missing JD skills:**",", ".join(missing) or "None / no JD keywords")
        st.write("**F15 Eligibility quick-check:** Location:",r["location"] or "—","| Your location:",st.session_state.profile["location"] or "—",
                 "| Work auth:",st.session_state.profile["work_authorization"] or "—")
        letter=st.text_area("F19 Tailored cover letter",cover_letter(st.session_state.profile,r),height=260)
        st.download_button("⬇ Cover letter .txt",letter,f"cover_{r['company']}_{r['role']}.txt".replace(" ","_"))
        summary=f"{st.session_state.profile['current_role']} with {st.session_state.profile['experience_years']} yrs experience in {', '.join(my[:6])}, applying for {r['role']} at {r['company']}."
        st.text_area("F20 Tailored summary",summary,height=70)
        email=f"Subject: Application for {r['role']} — {st.session_state.profile['full_name']}\n\nDear Hiring Team,\n\n{summary}\nNotice: {st.session_state.profile['notice_period']} | Expected CTC: {st.session_state.profile['expected_ctc']}\nResume attached.\n\nRegards,\n{st.session_state.profile['full_name']}\n{st.session_state.profile['phone']}"
        st.text_area("F21 Recruiter email draft"+(f" (to {r['recruiter_email']})" if r["recruiter_email"] else ""),email,height=170)
        st.write("**F22 Why company/role:**",st.session_state.answers["why_company"] or "Add in Answer Bank",
                 "|",st.session_state.answers["why_role"] or "Add in Answer Bank")
        st.write(f"**F23 Salary/notice answer:** Current {st.session_state.profile['current_ctc']} → Expected {st.session_state.profile['expected_ctc']}, Notice {st.session_state.profile['notice_period']}")
        st.code(f"F24 Suggested resume name: {st.session_state.profile['full_name'].replace(' ','_')}_{r['company'].replace(' ','_')}_{r['role'].replace(' ','_')}.pdf")

# ---------- 4 Queue ----------
elif screen.startswith("4 ·"):
    st.subheader("4 · Queue & Apply  (F25–F38, F45–F46)")
    df=st.session_state.jobs
    if df.empty: st.info("Upload jobs in Screen 1 first.")
    else:
        daily=st.number_input("F45 Daily application limit",1,100,20)
        applied_today=int(((df["status"]=="Applied")&(df["applied_on"]==str(date.today()))).sum())
        st.metric("Applied today / limit",f"{applied_today} / {daily}")
        sel=st.multiselect("F25 Select jobs for queue (default: Pending, top priority)",df.index,
            default=list(df[df["status"]=="Pending"].sort_values("priority_score",ascending=False).index[:10]),
            format_func=lambda i:f"{df.loc[i,'company']} — {df.loc[i,'role']} ({df.loc[i,'portal']})")
        c1,c2,c3=st.columns(3)
        dry=c1.toggle("F26 Dry-run (fill only, no submit)",True)
        review=c2.toggle("F38 Manual review before submit",True)
        submit=c3.toggle("F33 Allow auto-click Submit",False)
        d1,d2=st.columns(2); delay_min=d1.number_input("F34 Min delay sec",5,120,15); delay_max=d2.number_input("F34 Max delay sec",10,300,40)
        browser_mode=st.selectbox("F60 Browser mode",["hybrid","visible","headless"],
            help="Hybrid: headless only for direct ATS, visible fallback for login/captcha/OTP. Headless cannot solve captcha/OTP.")
        m1,m2=st.columns(2)
        max_steps=m1.number_input("F58 Max form steps",1,12,6)
        auto_next=m2.toggle("F58 Auto-click Next/Continue",True)
        if sel:
            _rows=[headless_analysis_row(df.loc[i]) for i in sel]
            _ok=sum(1 for x in _rows if x["Recommended mode"]=="Headless possible")
            st.info(f"Headless analysis: {_ok}/{len(sel)} headless-possible, {len(sel)-_ok} visible/hybrid. See Screen 8.")
        _pct,_miss=profile_completeness(st.session_state.profile)
        if _miss: st.warning("Profile missing: "+", ".join(_miss))
        st.write("**F27 Fill-plan preview**"); st.dataframe(fill_plan(st.session_state.profile),use_container_width=True)
        queue={"profile":st.session_state.profile,"answers":st.session_state.answers,
               "settings":{"dry_run":dry,"manual_review":review,"submit_enabled":submit,
                           "browser_mode":browser_mode,"daily_limit":int(daily),
                           "max_steps":int(max_steps),"auto_next":bool(auto_next),
                           "delay_min":int(delay_min),"delay_max":int(max(delay_max,delay_min+1))},
               "jobs":df.loc[sel,["company","role","link","apply_link","portal"]].to_dict("records") if sel else []}
        if len(sel)>daily: st.warning("Queue larger than daily limit. Reduce selection to avoid spam flags.")
        a,b=st.columns(2)
        a.download_button("⬇ 1) Download queue.json",json.dumps(queue,indent=2),"queue.json",disabled=(not sel or not st.session_state.profile.get("full_name") or not st.session_state.profile.get("email")))
        b.download_button("⬇ 2) Download runner.py (F28)",runner_code(),"runner.py")
        st.markdown("""
**Run locally (one time setup):**
```bash
pip install playwright rapidfuzz
playwright install chromium
python runner.py
```
Keep `queue.json`, `runner.py` in same folder. Set **Resume Local Path** in Profile Vault
(e.g. `C:/Users/You/Documents/resume.pdf`). Browser opens visibly with saved logins.
Runner fills fields + uploads resume + screenshots, then **pauses only for Login / Captcha / OTP / your review**.
Respect each portal's terms and daily limits; review before submitting.
""")
        if st.button("Mark selected as Queued"):
            st.session_state.jobs.loc[sel,"status"]="Queued"; audit(f"Queued {len(sel)} jobs"); st.success("Queued")
        res=st.file_uploader("F46 Import results.csv from runner",type=["csv"])
        if res:
          fh=hashlib.md5(res.getvalue()).hexdigest()
          if fh in st.session_state.processed_files:
            st.caption("This results file was already imported.")
          else:
            try:
                rdf=pd.read_csv(io.BytesIO(res.getvalue())).fillna("").astype(str)
                if not {"link","status"}.issubset(rdf.columns):
                    st.error("results.csv must contain link and status columns.")
                    rdf=pd.DataFrame(columns=["link","status"])
            except Exception as e:
                st.error(f"Could not read results.csv: {e}"); rdf=pd.DataFrame(columns=["link","status"])
            merged=0
            for _,x in rdf.iterrows():
                m=st.session_state.jobs["link"]==x["link"]
                if m.any():
                    st.session_state.jobs.loc[m,"status"]=x["status"]
                    if x["status"]=="Applied":
                        st.session_state.jobs.loc[m,"applied_on"]=str(date.today())
                        st.session_state.jobs.loc[m,"follow_up"]=str(date.today()+timedelta(days=7))  # F41
                    merged+=1
            st.session_state.processed_files.append(fh); audit(f"Imported {merged} runner results"); st.success(f"Merged {merged} results into tracker.")


# ---------- 4B Apply in Browser (Streamlit Cloud / mobile) ----------
elif screen.startswith("4B"):
    st.subheader("4B · Apply in Browser (works on Streamlit Cloud)")
    st.caption("Cloud cannot auto-submit on LinkedIn/Naukri type sites because login, captcha and OTP belong to your browser. This screen opens the job and gives copy-ready fields, then updates your tracker in one click.")
    df=st.session_state.jobs
    if df.empty:
        st.info("Upload jobs in Screen 1 first, or load demo jobs there.")
    else:
        pending=df[df["status"].isin(["Pending","Queued"])]
        choices=list(pending.index) if len(pending) else list(df.index)
        idx=st.selectbox("Select job",choices,format_func=lambda i:f"{df.loc[i,'company']} - {df.loc[i,'role']} ({df.loc[i,'status']})")
        r=df.loc[idx]; p=st.session_state.profile
        st.write(f"**{r['company']}** · {r['role']} · {r['location']} · {r['portal']} · {r['urgency']}")
        st.link_button("🌐 Open job application page", r.get("apply_link") or r["link"])
        st.write("**Copy-paste fields** (tap copy icon on each box):")
        for label,val in [("Full name",p["full_name"]),("Email",p["email"]),("Phone",p["phone"]),
                          ("LinkedIn",p["linkedin"]),("Current company",p["current_company"]),
                          ("Current role",p["current_role"]),("Experience years",p["experience_years"]),
                          ("Current CTC",p["current_ctc"]),("Expected CTC",p["expected_ctc"]),
                          ("Notice period",p["notice_period"]),("Location",p["location"])]:
            if val:
                st.caption(label); st.code(val,language=None)
        st.caption("Cover letter"); st.code(cover_letter(p,r),language=None)
        if st.session_state.answers.get("why_company"):
            st.caption("Why this company"); st.code(st.session_state.answers["why_company"],language=None)
        c1,c2,c3=st.columns(3)
        if c1.button("✅ Mark Applied"):
            st.session_state.jobs.loc[idx,"status"]="Applied"
            st.session_state.jobs.loc[idx,"applied_on"]=str(date.today())
            st.session_state.jobs.loc[idx,"follow_up"]=str(date.today()+timedelta(days=7))
            audit(f"Marked applied: {r['company']}"); st.success("Applied. Follow-up set after 7 days.")
        if c2.button("⏭ Mark Skipped"):
            st.session_state.jobs.loc[idx,"status"]="Skipped"; audit(f"Skipped: {r['company']}"); st.success("Skipped")
        if c3.button("🎤 Mark Interview"):
            st.session_state.jobs.loc[idx,"status"]="Interview"; audit(f"Interview: {r['company']}"); st.success("Interview stage saved")

# ---------- 5 Tracker ----------
elif screen.startswith("5"):
    st.subheader("5 · Tracker  (F39–F42)")
    df=st.session_state.jobs
    if df.empty: st.info("No jobs yet.")
    else:
        edited=st.data_editor(df,use_container_width=True,num_rows="dynamic",
            column_config={"status":st.column_config.SelectboxColumn(options=
            ["Pending","Queued","Filled","Needs Manual","Applied","Interview","Offer","Rejected","Skipped"]),
            "link":st.column_config.LinkColumn()})
        if st.button("💾 Save tracker edits"):
            # F41 auto follow-up for newly Applied without follow_up
            for i,r in edited.iterrows():
                if r["status"]=="Applied" and not r["follow_up"]:
                    edited.loc[i,"follow_up"]=str(date.today()+timedelta(days=7))
                    edited.loc[i,"applied_on"]=edited.loc[i,"applied_on"] or str(date.today())
            st.session_state.jobs=edited; audit("Tracker saved"); st.success("Saved")
        st.subheader("F40 Kanban (HTML/CSS/JS)")
        kanban_html(st.session_state.jobs)

# ---------- 6 Analytics ----------
elif screen.startswith("6"):
    st.subheader("6 · Analytics  (F43–F45)")
    df=st.session_state.jobs
    if df.empty: st.info("No jobs yet.")
    else:
        a,b,c,d=st.columns(4)
        a.metric("Total",len(df)); b.metric("Applied",int((df["status"]=="Applied").sum()))
        c.metric("Interviews",int((df["status"]=="Interview").sum())); d.metric("Offers",int((df["status"]=="Offer").sum()))
        st.write("**F43 Funnel by status**"); chart_counts(df["status"],"Status")
        st.write("**F44 By portal**"); chart_counts(df["portal"],"Portal")
        st.write("**Urgent deadlines**"); st.dataframe(df[df["urgency"].str.contains("Overdue|≤3",na=False)],use_container_width=True)

# ---------- 7 Export ----------
# ---------- 8 Headless analysis + health ----------
elif screen.startswith("8"):
    st.subheader("8 · Headless Analysis & Health Check  (F60)")
    st.markdown("""
**Analysis conclusion:** Headless is possible, but only as one mode inside a hybrid system.
Direct ATS forms (Greenhouse, Lever, Ashby, Workable, SmartRecruiters) often have no login,
so headless fill and submit can work. LinkedIn, Naukri, Indeed and Workday need your logged-in
session and frequently show OTP, captcha or multi-step checks, so visible mode is required there.
Headless does not bypass captcha or OTP. When a blocker appears, v2 marks the job **Needs Manual**
in headless mode, or automatically reopens it visible in hybrid mode.
Running headless inside Streamlit Cloud is not recommended: no user session, shared IP,
low free resources, and captcha cannot be solved by you there.
""")
    df=st.session_state.jobs
    if df.empty:
        st.info("Upload jobs in Screen 1 to analyse your actual list.")
    else:
        analysis=pd.DataFrame([headless_analysis_row(r) for _,r in df.iterrows()])
        a,b,c=st.columns(3)
        a.metric("Headless possible",int((analysis["Recommended mode"]=="Headless possible").sum()))
        b.metric("Visible only",int((analysis["Recommended mode"]=="Visible only").sum()))
        c.metric("Hybrid try",int((analysis["Recommended mode"]=="Hybrid try").sum()))
        st.dataframe(analysis,use_container_width=True)
        st.download_button("⬇ Download headless analysis CSV",analysis.to_csv(index=False),"headless_analysis.csv")
    st.subheader("Health check")
    if st.button("▶ Run self-tests"):
        tests=[]
        def check(name,fn):
            try: tests.append({"Test":name,"Result":"PASS" if fn() else "FAIL"})
            except Exception as e: tests.append({"Test":name,"Result":f"FAIL: {e}"})
        check("Duplicate column mapping",lambda: len(map_columns(pd.DataFrame(
            {"Company Name":["A"],"Employer":["B"],"Job Title":["Dev"],
             "Job URL":["https://boards.greenhouse.io/a/jobs/1"]})))==1)
        check("Direct Lever apply link",lambda: direct_apply_url("https://jobs.lever.co/acme/123").endswith("/apply"))
        check("Direct Ashby apply link",lambda: direct_apply_url("https://jobs.ashbyhq.com/acme/123").endswith("/application"))
        check("Portal detection",lambda: portal_of("https://www.naukri.com/x")=="Naukri")
        check("ATS score",lambda: ats_score(["python","sql"],"python sql excel")[0]==67)
        check("Runner code compiles",lambda: compile(runner_code(),"runner.py","exec") is None)
        check("Profile validation",lambda: validate_profile({"email":"bad","phone":"123","linkedin":""})!=[])
        st.dataframe(pd.DataFrame(tests),use_container_width=True)


else:
    st.subheader("7 · Export & Audit  (F47–F50)")
    df=st.session_state.jobs
    buf=io.BytesIO()
    with pd.ExcelWriter(buf,engine="openpyxl") as w:
        df.to_excel(w,index=False,sheet_name="Tracker")
        pd.DataFrame(st.session_state.audit).to_excel(w,index=False,sheet_name="Audit")
    st.download_button("⬇ F47 Export tracker Excel",buf.getvalue(),"job_tracker.xlsx",disabled=df.empty)
    st.download_button("⬇ Export CSV",df.to_csv(index=False),"job_tracker.csv",disabled=df.empty)
    backup={"jobs":df.to_dict("records"),"profile":st.session_state.profile,
            "answers":st.session_state.answers,"audit":st.session_state.audit}
    st.download_button("⬇ F49 Full backup JSON",json.dumps(backup,indent=2,default=str),"job_applier_backup.json")
    rb=st.file_uploader("F49 Restore backup JSON",type=["json"])
    if rb:
        fh=hashlib.md5(rb.getvalue()).hexdigest()
        if fh not in st.session_state.processed_files:
            try:
                d=json.loads(rb.getvalue().decode("utf-8"))
                jobs=pd.DataFrame(d.get("jobs",[]))
                for c in COLS:
                    if c not in jobs.columns: jobs[c]=""
                st.session_state.jobs=enrich(jobs[COLS]) if len(jobs) else jobs[COLS]
                st.session_state.profile.update(d.get("profile",{}))
                st.session_state.answers.update(d.get("answers",{}))
                st.session_state.audit=d.get("audit",[])
                st.session_state.processed_files.append(fh); st.success("Restored")
            except Exception as e: st.error(f"Invalid backup JSON: {e}")
    st.write("**F48 Audit log**"); st.dataframe(pd.DataFrame(st.session_state.audit),use_container_width=True)
    # F50 deploy pack
    zbuf=io.BytesIO()
    try: app_src=open(__file__,encoding="utf-8").read()
    except Exception: app_src="# app.py source unavailable in this runtime; use repo copy\n"
    with zipfile.ZipFile(zbuf,"w",zipfile.ZIP_DEFLATED) as z:
        z.writestr("app.py",app_src)
        z.writestr("requirements.txt","streamlit>=1.40\npandas>=2.2\nopenpyxl>=3.1\npypdf>=4.2\npython-docx>=1.1\nrapidfuzz>=3.9\nplotly>=5.22\n")
        z.writestr("requirements_local.txt","streamlit>=1.40\npandas>=2.2\nopenpyxl>=3.1\npypdf>=4.2\npython-docx>=1.1\nrapidfuzz>=3.9\nplotly>=5.22\nplaywright>=1.45\n")
        z.writestr("runner.py",runner_code())
        z.writestr("README.md","# Deploy free\n1. Push app.py + requirements.txt to GitHub\n2. share.streamlit.io > New app > app.py\n3. Local runner: pip install playwright && playwright install chromium && python runner.py\n")
    st.download_button("⬇ F50 Download deploy-pack ZIP",zbuf.getvalue(),"job_applier_deploy_pack.zip")
    st.caption("Streamlit Cloud free tier sleeps when idle and has no persistent disk: use Backup JSON (F49) to save state.")
