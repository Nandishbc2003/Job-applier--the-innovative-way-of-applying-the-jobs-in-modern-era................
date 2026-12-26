# Job Application Applier v2 (60 features)

## Headless analysis
- Headless possible: Greenhouse, Lever, Ashby, Workable, SmartRecruiters (direct ATS form, usually no login)
- Visible only: LinkedIn, Naukri, Indeed, Workday, Foundit, Shine, Wellfound, Instahyre
- Hybrid (recommended): headless first for eligible jobs, visible fallback on login/captcha/OTP/validation
- Headless does NOT bypass captcha/OTP. Blocked jobs become Needs Manual or reopen visible in hybrid.
- Headless inside Streamlit Cloud is not recommended: no user session, shared IP, captcha cannot be solved there.

## GitHub + Streamlit Cloud
Upload app.py + requirements.txt to repo root. share.streamlit.io -> Create app -> main file app.py.

## Local runner (auto-fill)
pip install -r requirements_local.txt
playwright install chromium
python runner.py   (queue.json from Screen 4 in same folder)

## v2 upgrades
RapidFuzz fuzzy column mapping, pypdf resume parsing, Plotly analytics, direct ATS apply links,
profile completeness gate, iframe/shadow-DOM filling, label/autocomplete mapping, custom dropdowns,
radio/checkbox rules, multi-step Next loop, popup tab handling, success/validation detection,
headless/hybrid modes, Screen 8 headless analysis + health-check self-tests.
