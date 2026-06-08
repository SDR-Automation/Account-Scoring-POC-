import streamlit as st
import pandas as pd
import json
import re
import os
import requests
from groq import Groq
from io import BytesIO
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from pymongo import MongoClient
from pymongo.errors import ConnectionFailure
import datetime

# ── CREDENTIALS ───────────────────────────────────────────────────────────────
GROQ_API_KEY   = st.secrets.get("GROQ_API_KEY")   or os.environ.get("GROQ_API_KEY")
MONGO_URI      = st.secrets.get("MONGO_URI")       or os.environ.get("MONGO_URI")
APOLLO_API_KEY = st.secrets.get("APOLLO_API_KEY")  or os.environ.get("APOLLO_API_KEY")

client = Groq(api_key=GROQ_API_KEY)

# ── APOLLO TARGET TITLES ──────────────────────────────────────────────────────
TARGET_TITLES = [
    "CISO", "Chief Information Security Officer",
    "CTO", "Chief Technology Officer",
    "VP Engineering", "VP of Engineering",
    "Head of Security", "Head of Engineering",
    "Director of Security", "Director of Engineering",
    "VP Security", "VP of Security",
    "Head of AppSec", "Application Security Lead",
    "Engineering Manager", "Chief Product Officer",
    "CPO", "Head of Infrastructure", "VP Infrastructure",
    "Security Director", "VP Product",
]

# ── MONGODB ───────────────────────────────────────────────────────────────────
@st.cache_resource
def get_mongo_client():
    if not MONGO_URI:
        return None
    try:
        mc = MongoClient(MONGO_URI, serverSelectionTimeoutMS=5000)
        mc.admin.command("ping")
        return mc
    except ConnectionFailure:
        return None


def get_db():
    mc = get_mongo_client()
    if mc is None:
        return None
    return mc["ebryx_lead_intelligence"]


def save_run(file_name, df_input, df_results, df_pocs=None):
    db = get_db()
    if db is None:
        return None
    now    = datetime.datetime.utcnow()
    run_id = now.strftime("%Y%m%d_%H%M%S")
    doc    = {
        "run_id":          run_id,
        "timestamp":       now,
        "file_name":       file_name,
        "total_companies": len(df_results),
        "summary": {
            "very_high": int(len(df_results[df_results["index_score"] >= 40])),
            "high":      int(len(df_results[(df_results["index_score"] >= 30) & (df_results["index_score"] < 40)])),
            "medium":    int(len(df_results[(df_results["index_score"] >= 20) & (df_results["index_score"] < 30)])),
            "low":       int(len(df_results[df_results["index_score"] < 20])),
        },
        "input_records":   df_input.to_dict(orient="records"),
        "scored_records":  df_results.to_dict(orient="records"),
        "poc_records":     df_pocs.to_dict(orient="records") if df_pocs is not None and not df_pocs.empty else [],
    }
    result = db["runs"].insert_one(doc)
    return run_id, str(result.inserted_id)


def load_all_runs():
    db = get_db()
    if db is None:
        return []
    cursor = db["runs"].find(
        {},
        {"run_id": 1, "timestamp": 1, "file_name": 1, "total_companies": 1, "summary": 1, "_id": 1}
    ).sort("timestamp", -1).limit(50)
    return list(cursor)


def load_run_by_id(run_id):
    db = get_db()
    if db is None:
        return None
    return db["runs"].find_one({"run_id": run_id})


def delete_run_by_id(run_id):
    db = get_db()
    if db is None:
        return
    db["runs"].delete_one({"run_id": run_id})


# ── STREAMLIT CONFIG ──────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Ebryx Lead Intelligence",
    page_icon="●",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Bebas+Neue&family=DM+Mono:wght@400;500&family=DM+Sans:wght@300;400;500;600&display=swap');

:root {
    --black:        #0E0E0E;
    --black-2:      #141414;
    --black-3:      #1a1a1a;
    --black-4:      #222222;
    --black-5:      #2d2d2d;
    --red:          #C41A1A;
    --red-bright:   #FF4040;
    --red-light:    rgba(196,26,26,0.12);
    --red-border:   rgba(196,26,26,0.3);
    --white:        #FFFFFF;
    --grey-1:       #F0F0F0;
    --grey-2:       #A0A0A0;
    --grey-3:       #5a5a5a;
    --grey-4:       #3a3a3a;
    --border:       #2a2a2a;
    --border-red:   rgba(196,26,26,0.4);
}

html, body, [class*="css"] { font-family: 'DM Sans', sans-serif; background-color: var(--black); color: var(--grey-1); }
.stApp { background: var(--black); }
#MainMenu, footer, header { visibility: hidden; }
.block-container { padding: 0 !important; max-width: 100% !important; }

[data-testid="stSidebar"] { background: var(--black-2) !important; border-right: 1px solid var(--border) !important; }
[data-testid="stSidebar"] * { color: var(--grey-1) !important; }

.db-badge { display: inline-flex; align-items: center; gap: 6px; font-family: 'DM Mono', monospace; font-size: 0.62rem; letter-spacing: 0.12em; text-transform: uppercase; border-radius: 4px; padding: 5px 12px; margin-bottom: 18px; }
.db-badge.connected    { background: rgba(0,191,89,0.08);  border: 1px solid rgba(0,191,89,0.25);  color: #00BF59; }
.db-badge.disconnected { background: rgba(196,26,26,0.08); border: 1px solid rgba(196,26,26,0.25); color: #FF4040; }
.db-dot { width: 6px; height: 6px; border-radius: 50%; }
.db-dot.on  { background: #00BF59; box-shadow: 0 0 5px rgba(0,191,89,0.5); }
.db-dot.off { background: #FF4040; }

.run-card { background: var(--black-3); border: 1px solid var(--border); border-radius: 5px; padding: 12px 14px; margin-bottom: 8px; }
.run-card.active { border-color: var(--red); border-left: 2px solid var(--red); }
.run-ts   { font-family: 'DM Mono', monospace; font-size: 0.6rem; color: var(--grey-3); letter-spacing: 0.1em; margin-bottom: 4px; }
.run-file { font-size: 0.78rem; color: var(--grey-1); font-weight: 500; margin-bottom: 6px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.run-pills { display: flex; gap: 5px; flex-wrap: wrap; }
.rpill { font-family: 'DM Mono', monospace; font-size: 0.58rem; padding: 2px 7px; border-radius: 3px; }
.rpill.vh  { background: rgba(255,64,64,0.15);  color: #FF4040; border: 1px solid rgba(255,64,64,0.3); }
.rpill.hi  { background: rgba(255,140,0,0.15);  color: #FF8C00; border: 1px solid rgba(255,140,0,0.3); }
.rpill.med { background: rgba(160,160,160,0.1); color: #A0A0A0; border: 1px solid rgba(160,160,160,0.2); }
.rpill.lo  { background: rgba(90,90,90,0.1);    color: #5a5a5a; border: 1px solid rgba(90,90,90,0.2); }

.topnav { background: var(--black-2); border-bottom: 1px solid var(--border); padding: 0 48px; display: flex; align-items: center; justify-content: space-between; height: 60px; }
.topnav-left { display: flex; align-items: center; gap: 32px; }
.topnav-brand { font-family: 'Bebas Neue', sans-serif; font-size: 1.4rem; letter-spacing: 0.12em; color: var(--white); display: flex; align-items: center; gap: 10px; }
.topnav-dot { width: 10px; height: 10px; background: var(--red); border-radius: 50%; display: inline-block; box-shadow: 0 0 8px rgba(196,26,26,0.6); }
.topnav-divider { width: 1px; height: 24px; background: var(--border); }
.topnav-tag { font-family: 'DM Mono', monospace; font-size: 0.68rem; color: var(--grey-3); letter-spacing: 0.1em; text-transform: uppercase; border: 1px solid var(--border); padding: 4px 10px; border-radius: 4px; }
.topnav-right { display: flex; align-items: center; gap: 8px; font-family: 'DM Mono', monospace; font-size: 0.68rem; color: var(--red-bright); letter-spacing: 0.1em; }
.live-dot { width: 7px; height: 7px; background: var(--red-bright); border-radius: 50%; animation: blink 1.5s infinite; }
@keyframes blink { 0%,100%{opacity:1} 50%{opacity:0.3} }

.hero { background: var(--black); padding: 60px 48px 48px; border-bottom: 1px solid var(--border); position: relative; overflow: hidden; text-align: center; display: flex; flex-direction: column; align-items: center; justify-content: center; }
.hero::after { content: ''; position: absolute; bottom: 0; left: 0; right: 0; height: 1px; background: linear-gradient(90deg, transparent, var(--red), transparent); }
.hero-label { font-family: 'DM Mono', monospace; font-size: 0.68rem; color: var(--red-bright); letter-spacing: 0.2em; text-transform: uppercase; margin-bottom: 16px; display: flex; align-items: center; justify-content: center; gap: 10px; }
.hero-label::before { content: ''; width: 20px; height: 1px; background: var(--red); }
.hero-label::after  { content: ''; width: 20px; height: 1px; background: var(--red); }
.hero-h1 { font-family: 'Bebas Neue', sans-serif; font-size: 5rem; line-height: 0.95; letter-spacing: 0.03em; color: var(--white); margin-bottom: 20px; text-align: center; }
.hero-h1 .red { color: var(--red-bright); }
.hero-p { font-size: 0.95rem; color: var(--grey-2); max-width: 500px; line-height: 1.8; font-weight: 300; text-align: center; margin: 0 auto; }
.hero-bg-text { position: absolute; left: 50%; top: 50%; transform: translate(-50%, -50%); font-family: 'Bebas Neue', sans-serif; font-size: 14rem; color: rgba(196,26,26,0.03); letter-spacing: 0.05em; user-select: none; pointer-events: none; line-height: 1; white-space: nowrap; }

.sec-hdr { font-family: 'DM Mono', monospace; font-size: 0.62rem; font-weight: 500; color: var(--grey-3); letter-spacing: 0.2em; text-transform: uppercase; margin-bottom: 20px; display: flex; align-items: center; gap: 12px; }
.sec-hdr::after { content: ''; flex: 1; height: 1px; background: var(--border); }

.req-card { background: var(--black-3); border: 1px solid var(--border); border-top: 2px solid var(--red); border-radius: 6px; padding: 16px 18px; margin-bottom: 20px; }
.req-card-title { font-family: 'DM Mono', monospace; font-size: 0.62rem; color: var(--grey-3); letter-spacing: 0.15em; text-transform: uppercase; margin-bottom: 12px; }
.col-pill { display: inline-block; background: var(--red-light); border: 1px solid var(--red-border); color: var(--red-bright); padding: 3px 10px; border-radius: 3px; font-family: 'DM Mono', monospace; font-size: 0.72rem; margin: 2px; letter-spacing: 0.05em; }

.audit-card { background: var(--black-3); border: 1px solid var(--border); border-radius: 6px; padding: 16px 18px; margin-bottom: 12px; }
.audit-row { display: flex; justify-content: space-between; align-items: center; margin-bottom: 6px; }
.audit-key { font-family: 'DM Mono', monospace; font-size: 0.6rem; color: var(--grey-3); letter-spacing: 0.12em; text-transform: uppercase; }
.audit-val { font-family: 'DM Mono', monospace; font-size: 0.7rem; color: var(--grey-1); }

.metrics-row { display: grid; grid-template-columns: repeat(5, 1fr); gap: 10px; margin-bottom: 24px; }
.met-card { background: var(--black-2); border: 1px solid var(--border); border-radius: 6px; padding: 16px 12px; text-align: center; position: relative; }
.met-card::after { content: ''; position: absolute; bottom: 0; left: 0; right: 0; height: 2px; border-radius: 0 0 6px 6px; }
.met-card.c-total::after { background: var(--border); }
.met-card.c-vh::after    { background: var(--red-bright); }
.met-card.c-high::after  { background: #FF8C00; }
.met-card.c-med::after   { background: #A0A0A0; }
.met-card.c-low::after   { background: var(--black-5); }
.met-num { font-family: 'Bebas Neue', sans-serif; font-size: 2.2rem; line-height: 1; margin-bottom: 2px; }
.met-lbl { font-family: 'DM Mono', monospace; font-size: 0.58rem; color: var(--grey-3); letter-spacing: 0.15em; text-transform: uppercase; }

.poc-card { background: var(--black-3); border: 1px solid var(--border); border-radius: 6px; padding: 14px 16px; margin-bottom: 8px; }
.poc-name { font-family: 'Bebas Neue', sans-serif; font-size: 1rem; color: var(--white); letter-spacing: 0.05em; margin-bottom: 4px; }
.poc-title { font-family: 'DM Mono', monospace; font-size: 0.68rem; color: var(--red-bright); letter-spacing: 0.06em; margin-bottom: 6px; }
.poc-detail { font-size: 0.75rem; color: var(--grey-3); line-height: 1.8; }

.sb-row { display: flex; align-items: center; gap: 10px; margin-bottom: 9px; }
.sb-lbl { font-family: 'DM Mono', monospace; font-size: 0.65rem; color: var(--grey-3); width: 140px; flex-shrink: 0; letter-spacing: 0.04em; }
.sb-track { flex: 1; height: 4px; background: var(--black-5); border-radius: 2px; overflow: hidden; }
.sb-fill  { height: 100%; border-radius: 2px; }
.sb-val   { font-family: 'Bebas Neue', sans-serif; font-size: 1rem; width: 22px; text-align: right; letter-spacing: 0.05em; }

.detail-label { font-family: 'DM Mono', monospace; font-size: 0.6rem; color: var(--grey-3); text-transform: uppercase; letter-spacing: 0.15em; margin-bottom: 5px; }
.detail-value { font-size: 0.88rem; color: var(--grey-1); font-weight: 500; }
.rationale-box { background: var(--black-3); border: 1px solid var(--border); border-left: 2px solid var(--grey-4); border-radius: 4px; padding: 14px 16px; font-size: 0.8rem; color: var(--grey-2); line-height: 1.7; }
.action-box { background: var(--red-light); border: 1px solid var(--red-border); border-left: 2px solid var(--red); border-radius: 4px; padding: 14px 16px; font-size: 0.8rem; color: var(--grey-1); line-height: 1.7; font-weight: 500; }
.up-placeholder { border: 1px dashed var(--border); border-radius: 6px; padding: 32px 20px; text-align: center; }
.empty-st { display: flex; flex-direction: column; align-items: center; justify-content: center; padding: 100px 40px; text-align: center; }
.empty-icon  { font-family: 'Bebas Neue', sans-serif; font-size: 5rem; color: var(--black-4); line-height: 1; margin-bottom: 16px; }
.empty-title { font-family: 'Bebas Neue', sans-serif; font-size: 1.6rem; color: var(--black-5); letter-spacing: 0.08em; margin-bottom: 8px; }
.empty-sub   { font-size: 0.8rem; color: var(--grey-3); line-height: 1.8; max-width: 280px; }

.stFileUploader > div { background: var(--black-3) !important; border: 1px dashed var(--border) !important; border-radius: 6px !important; }
.stFileUploader label { color: var(--grey-2) !important; font-family: 'DM Mono', monospace !important; font-size: 0.68rem !important; letter-spacing: 0.15em !important; text-transform: uppercase !important; }
.stButton > button { background: var(--red) !important; color: var(--white) !important; font-family: 'Bebas Neue', sans-serif !important; font-size: 1rem !important; letter-spacing: 0.15em !important; border: none !important; border-radius: 4px !important; padding: 14px 24px !important; width: 100% !important; text-transform: uppercase !important; transition: all 0.15s ease !important; }
.stButton > button:hover { background: var(--red-bright) !important; box-shadow: 0 4px 20px rgba(196,26,26,0.4) !important; transform: translateY(-1px) !important; }
.stDownloadButton > button { background: var(--black-3) !important; color: var(--grey-1) !important; font-family: 'Bebas Neue', sans-serif !important; font-size: 1rem !important; letter-spacing: 0.15em !important; border: 1px solid var(--border-red) !important; border-radius: 4px !important; padding: 14px 24px !important; width: 100% !important; text-transform: uppercase !important; transition: all 0.15s ease !important; }
.stDownloadButton > button:hover { background: var(--red-light) !important; border-color: var(--red) !important; }
.stProgress > div > div { background: linear-gradient(90deg, var(--red), var(--red-bright)) !important; border-radius: 2px !important; }
.stProgress > div { background: var(--black-4) !important; border-radius: 2px !important; height: 4px !important; }
div[data-testid="stDataFrame"] { border-radius: 6px !important; border: 1px solid var(--border) !important; overflow: hidden !important; }
.stSelectbox > div > div { background: var(--black-3) !important; border: 1px solid var(--border) !important; border-radius: 4px !important; color: var(--grey-1) !important; font-family: 'DM Mono', monospace !important; font-size: 0.78rem !important; }
.stMultiSelect > div > div { background: var(--black-3) !important; border: 1px solid var(--border) !important; border-radius: 4px !important; }
div[data-testid="stExpander"] { background: var(--black-2) !important; border: 1px solid var(--border) !important; border-radius: 4px !important; margin-bottom: 6px !important; }
div[data-testid="stExpander"]:hover { border-color: var(--border-red) !important; }
label[data-testid="stWidgetLabel"] { color: var(--grey-3) !important; font-family: 'DM Mono', monospace !important; font-size: 0.62rem !important; font-weight: 500 !important; letter-spacing: 0.15em !important; text-transform: uppercase !important; }
.stSuccess > div { background: rgba(196,26,26,0.06) !important; border: 1px solid rgba(196,26,26,0.2) !important; border-radius: 4px !important; color: var(--red-bright) !important; font-family: 'DM Mono', monospace !important; font-size: 0.78rem !important; }
.stWarning > div { background: rgba(255,140,0,0.06) !important; border: 1px solid rgba(255,140,0,0.2) !important; border-radius: 4px !important; }
.stError > div   { background: rgba(196,26,26,0.08) !important; border: 1px solid rgba(196,26,26,0.3) !important; border-radius: 4px !important; }
</style>
""", unsafe_allow_html=True)


# ── HELPERS ───────────────────────────────────────────────────────────────────
def score_color_ui(v):
    if v >= 8:   return "#FF4040"
    elif v >= 6: return "#FF8C00"
    elif v >= 4: return "#A0A0A0"
    else:        return "#5a5a5a"


# ── GROQ SCORING ──────────────────────────────────────────────────────────────
def build_prompt(companies):
    companies_text = "\n".join(
        f"{i+1}. {json.dumps(c, ensure_ascii=False)}" for i, c in enumerate(companies)
    )
    return f"""
You are an expert B2B sales intelligence analyst for Ebryx, a cybersecurity firm specializing in AppSec and compliance testing.
For each company below, you are given only the company name and website.
You must use your own knowledge to research each company and infer all details.

COMPANIES TO ANALYZE:
{companies_text}

Research and provide: specialities, industry, estimated revenue, employee size, region, funding stage.

Score each on 5 dimensions (0-10):
1. STRATEGIC FIT: 0-2=Outside ICP, 3-5=Partial, 6-8=Strong, 9-10=Ideal ICP
2. REVENUE POTENTIAL: 0-2=<50emp, 3-4=50-100, 5-6=100-300, 7-8=300-1000, 9-10=Enterprise
3. REGULATORY PRESSURE: 0-2=Unregulated, 3-4=Mild, 5-6=SOC2/ISO, 7-8=PCI/GDPR, 9-10=Active audits
4. CYBERSECURITY CRITICALITY: 0-2=Internal, 3-4=Limited, 5-6=Customer-facing, 7-8=Financial, 9-10=Mission-critical
5. VALUE-ADD: 0-2=Commodity, 3-4=Some diff, 5-6=AppSec overlap, 7-8=Clear edge, 9-10=Unique

INDEX SCORE = sum of all 5 (max 50). 40-50=Very High, 30-39=High, 20-29=Medium, 0-19=Low

Return ONLY a valid JSON array. No markdown. Start with [ end with ]
Each object must have: company_name, website, specialities, industry, company_revenue,
employee_size, region, funding_stage, strategic_fit, revenue_potential, regulatory_pressure,
cybersecurity_criticality, value_add, index_score, priority, sales_action, rationale
"""


def score_chunk(companies):
    response = client.chat.completions.create(
        model="llama-3.3-70b-versatile",
        messages=[{"role": "user", "content": build_prompt(companies)}],
        temperature=0.2,
        max_tokens=4000,
    )
    raw   = response.choices[0].message.content.strip()
    raw   = re.sub(r"```json|```", "", raw).strip()
    match = re.search(r"\[.*\]", raw, re.DOTALL)
    if match:
        raw = match.group(0)
    return json.loads(raw)


def score_all(df, prog, status, chunk_size=5):
    companies   = df.to_dict(orient="records")
    all_results = []
    total       = len(companies)

    for i in range(0, total, chunk_size):
        chunk = companies[i: i + chunk_size]
        end   = min(i + chunk_size, total)
        pct   = int((end / total) * 100)
        status.markdown(f"<p style='font-family:DM Mono,monospace;font-size:0.75rem;color:#5a5a5a;'>> SCORING {i+1}–{end} / {total}</p>", unsafe_allow_html=True)
        prog.progress(pct)
        try:
            results = score_chunk(chunk)
            all_results.extend(results)
        except Exception as e:
            st.warning(f"Batch {i+1}–{end} error: {e}")

    status.markdown("<p style='font-family:DM Mono,monospace;font-size:0.75rem;color:#FF4040;'>> SCORING COMPLETE</p>", unsafe_allow_html=True)
    prog.progress(100)

    if not all_results:
        return pd.DataFrame()

    df_r = pd.DataFrame(all_results)
    if "index_score" in df_r.columns:
        df_r = df_r.sort_values("index_score", ascending=False).reset_index(drop=True)
    return df_r


# ── APOLLO POC FINDER ─────────────────────────────────────────────────────────
def find_pocs_apollo(company_name: str, domain: str, max_pocs: int = 5) -> list:
    if not APOLLO_API_KEY:
        return []

    domain = domain.replace("https://", "").replace("http://", "").replace("www.", "").strip("/").split("/")[0]

    payload = {
        "api_key":              APOLLO_API_KEY,
        "q_organization_name":  company_name,
        "organization_domains": [domain],
        "person_titles":        TARGET_TITLES,
        "page":                 1,
        "per_page":             max_pocs,
        "contact_email_status": ["verified", "guessed", "unavailable", "bounced", "pending_manual_fulfillment"],
    }

    try:
        response = requests.post(
            "https://api.apollo.io/v1/mixed_people/search",
            json=payload,
            timeout=15
        )
        if response.status_code != 200:
            return []

        people  = response.json().get("people", [])
        results = []

        for person in people:
            email = person.get("email", "") or person.get("contact", {}).get("email", "")
            phones = person.get("phone_numbers", [])
            phone  = phones[0].get("sanitized_number", "") if phones else ""

            results.append({
                "poc_name":      f"{person.get('first_name','')} {person.get('last_name','')}".strip(),
                "poc_title":     person.get("title", ""),
                "poc_seniority": person.get("seniority", ""),
                "poc_email":     email,
                "poc_linkedin":  person.get("linkedin_url", ""),
                "poc_phone":     phone,
                "poc_city":      person.get("city", ""),
                "poc_country":   person.get("country", ""),
            })

        return results

    except Exception:
        return []


def find_all_pocs(df_scored: pd.DataFrame, prog, status) -> pd.DataFrame:
    all_poc_rows = []
    total        = len(df_scored)

    for i, (_, row) in enumerate(df_scored.iterrows()):
        company = row.get("company_name", "")
        website = row.get("website", "")
        pct     = int(((i + 1) / total) * 100)

        status.markdown(f"<p style='font-family:DM Mono,monospace;font-size:0.75rem;color:#5a5a5a;'>> SEARCHING POCS: {company}</p>", unsafe_allow_html=True)
        prog.progress(pct)

        pocs = find_pocs_apollo(company, website, max_pocs=5)

        base = {
            "company_name":  company,
            "website":       website,
            "industry":      row.get("industry", ""),
            "index_score":   row.get("index_score", 0),
            "priority":      row.get("priority", ""),
            "sales_action":  row.get("sales_action", ""),
        }

        if pocs:
            for poc in pocs:
                all_poc_rows.append({**base, **poc})
        else:
            all_poc_rows.append({
                **base,
                "poc_name": "No POCs found", "poc_title": "",
                "poc_seniority": "", "poc_email": "",
                "poc_linkedin": "", "poc_phone": "",
                "poc_city": "", "poc_country": "",
            })

    status.markdown("<p style='font-family:DM Mono,monospace;font-size:0.75rem;color:#FF4040;'>> POC SEARCH COMPLETE</p>", unsafe_allow_html=True)
    prog.progress(100)
    return pd.DataFrame(all_poc_rows)


# ── EXCEL EXPORT ──────────────────────────────────────────────────────────────
def _apply_styles(ws, df, header_color, score_col=None, priority_col=None):
    thin = Border(
        left=Side(style='thin',   color='CCCCCC'),
        right=Side(style='thin',  color='CCCCCC'),
        top=Side(style='thin',    color='CCCCCC'),
        bottom=Side(style='thin', color='CCCCCC')
    )
    HEADER_FILL = PatternFill(fill_type="solid", fgColor=header_color)

    for cn in range(1, len(df.columns) + 1):
        c           = ws.cell(row=1, column=cn)
        c.fill      = HEADER_FILL
        c.font      = Font(bold=True, color="FFFFFF", size=11, name="Calibri")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border    = thin
    ws.row_dimensions[1].height = 40

    priority_map = {
        "Very High": ("00BF59", "FFFFFF"),
        "High":      ("FFD900", "000000"),
        "Medium":    ("FF9900", "FFFFFF"),
        "Low":       ("E63333", "FFFFFF"),
    }

    def score_color(s):
        if s >= 40:   return ("00BF59", "FFFFFF")
        elif s >= 30: return ("FFD900", "000000")
        elif s >= 20: return ("FF9900", "FFFFFF")
        else:         return ("E63333", "FFFFFF")

    for rn in range(2, len(df) + 2):
        row_bg = "FFFFFF" if rn % 2 == 0 else "F7F7F7"
        for cn in range(1, len(df.columns) + 1):
            c           = ws.cell(row=rn, column=cn)
            c.fill      = PatternFill(fill_type="solid", fgColor=row_bg)
            c.font      = Font(color="1A1A1A", size=10, name="Calibri")
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)
            c.border    = thin
        ws.row_dimensions[rn].height = 18

        if priority_col:
            pval = str(ws.cell(row=rn, column=priority_col).value).strip()
            if pval in priority_map:
                bg, fg      = priority_map[pval]
                c           = ws.cell(row=rn, column=priority_col)
                c.fill      = PatternFill(fill_type="solid", fgColor=bg)
                c.font      = Font(bold=True, color=fg, size=10, name="Calibri")
                c.alignment = Alignment(horizontal="center", vertical="center")

        if score_col:
            try:
                sval        = int(ws.cell(row=rn, column=score_col).value)
                bg, fg      = score_color(sval)
                c           = ws.cell(row=rn, column=score_col)
                c.fill      = PatternFill(fill_type="solid", fgColor=bg)
                c.font      = Font(bold=True, color=fg, size=11, name="Calibri")
                c.alignment = Alignment(horizontal="center", vertical="center")
            except:
                pass

    for cn, col in enumerate(df.columns, 1):
        try:
            mx = max(len(str(col)), df[col].astype(str).map(len).max() if len(df) > 0 else 0)
        except:
            mx = len(str(col))
        ws.column_dimensions[get_column_letter(cn)].width = min(mx + 4, 50)

    ws.freeze_panes = "A2"


def export_excel(df_scored, df_pocs=None):
    output = BytesIO()

    sc_output_cols = [
        "company_name", "website", "specialities", "industry",
        "company_revenue", "employee_size", "region", "funding_stage",
        "strategic_fit", "revenue_potential", "regulatory_pressure",
        "cybersecurity_criticality", "value_add", "index_score",
        "priority", "sales_action", "rationale",
    ]
    sc_headers = [
        "Company Name", "Website", "Company Specialities", "Industry",
        "Company Revenue", "Employee Size", "Region", "Funding Stage",
        "Strategic Fit (0-10)", "Revenue Potential (0-10)",
        "Regulatory Pressure (0-10)", "Cybersecurity Criticality (0-10)",
        "Value-Add / Differentiation (0-10)", "Total Index Score (0-50)",
        "Priority for Outreach", "Sales Action", "Rationale",
    ]

    sc_data   = [[str(row.get(col, "")) for col in sc_output_cols] for _, row in df_scored.iterrows()]
    df_sc_exp = pd.DataFrame(sc_data, columns=sc_headers)

    with pd.ExcelWriter(output, engine="openpyxl") as writer:

        # ── Sheet 1: Scored Companies ──
        df_sc_exp.to_excel(writer, index=False, sheet_name="Scored Companies")
        ws1 = writer.sheets["Scored Companies"]
        _apply_styles(ws1, df_sc_exp, header_color="0D0D33", score_col=14, priority_col=15)

        # ── Sheet 2: POC Contacts (if available) ──
        if df_pocs is not None and not df_pocs.empty:
            poc_output_cols = [
                "company_name", "website", "industry", "index_score", "priority",
                "poc_name", "poc_title", "poc_seniority",
                "poc_email", "poc_phone", "poc_linkedin",
                "poc_city", "poc_country", "sales_action",
            ]
            poc_headers = [
                "Company Name", "Website", "Industry", "Index Score", "Priority",
                "POC Name", "POC Title", "Seniority",
                "Email", "Phone", "LinkedIn URL",
                "City", "Country", "Sales Action",
            ]

            poc_data   = [[str(row.get(col, "")) for col in poc_output_cols] for _, row in df_pocs.iterrows()]
            df_poc_exp = pd.DataFrame(poc_data, columns=poc_headers)

            df_poc_exp.to_excel(writer, index=False, sheet_name="POC Contacts")
            ws2 = writer.sheets["POC Contacts"]
            _apply_styles(ws2, df_poc_exp, header_color="1A3A5C", score_col=4, priority_col=5)

    output.seek(0)
    return output


def export_poc_csv(df_pocs):
    return df_pocs.to_csv(index=False).encode("utf-8")


# ── SIDEBAR ───────────────────────────────────────────────────────────────────
def render_sidebar():
    with st.sidebar:
        db_connected = get_mongo_client() is not None

        if db_connected:
            st.markdown('<div class="db-badge connected"><span class="db-dot on"></span>ATLAS CONNECTED</div>', unsafe_allow_html=True)
        else:
            st.markdown('<div class="db-badge disconnected"><span class="db-dot off"></span>NO DB CONNECTION</div>', unsafe_allow_html=True)
            st.markdown("<p style='font-family:DM Mono,monospace;font-size:0.62rem;color:#5a5a5a;line-height:1.8;'>Set <b style='color:#A0A0A0'>MONGO_URI</b> in secrets.toml to enable logging.</p>", unsafe_allow_html=True)

        apollo_ok = bool(APOLLO_API_KEY)
        apollo_color = "#00BF59" if apollo_ok else "#5a5a5a"
        apollo_label = "APOLLO CONNECTED" if apollo_ok else "APOLLO NOT SET"
        st.markdown(f'<div class="db-badge" style="background:rgba(0,0,0,0.2);border:1px solid #2a2a2a;color:{apollo_color};"><span class="db-dot" style="background:{apollo_color};"></span>{apollo_label}</div>', unsafe_allow_html=True)

        st.markdown('<div class="sec-hdr" style="margin-top:12px;">Audit Log</div>', unsafe_allow_html=True)

        if not db_connected:
            st.markdown("<p style='font-family:DM Mono,monospace;font-size:0.6rem;color:#3a3a3a;'>No runs logged.</p>", unsafe_allow_html=True)
            return

        runs = load_all_runs()
        if not runs:
            st.markdown("<p style='font-family:DM Mono,monospace;font-size:0.6rem;color:#3a3a3a;'>No runs yet.</p>", unsafe_allow_html=True)
            return

        active_run = st.session_state.get("loaded_run_id")

        for run in runs:
            run_id  = run["run_id"]
            ts      = run["timestamp"].strftime("%Y-%m-%d  %H:%M UTC")
            fname   = run.get("file_name", "unknown")
            summary = run.get("summary", {})
            total   = run.get("total_companies", 0)
            active  = "active" if run_id == active_run else ""

            pills = ""
            if summary.get("very_high", 0): pills += f'<span class="rpill vh">{summary["very_high"]} VH</span>'
            if summary.get("high", 0):      pills += f'<span class="rpill hi">{summary["high"]} HI</span>'
            if summary.get("medium", 0):    pills += f'<span class="rpill med">{summary["medium"]} MED</span>'
            if summary.get("low", 0):       pills += f'<span class="rpill lo">{summary["low"]} LO</span>'

            st.markdown(f"""
            <div class="run-card {active}">
                <div class="run-ts">{ts}</div>
                <div class="run-file" title="{fname}">{fname}</div>
                <div style="font-family:'DM Mono',monospace;font-size:0.58rem;color:#3a3a3a;margin-bottom:6px;">{total} companies</div>
                <div class="run-pills">{pills}</div>
            </div>
            """, unsafe_allow_html=True)

            col_load, col_del = st.columns([3, 1])
            with col_load:
                if st.button("Load", key=f"load_{run_id}"):
                    doc = load_run_by_id(run_id)
                    if doc and doc.get("scored_records"):
                        st.session_state["df_results"]      = pd.DataFrame(doc["scored_records"])
                        st.session_state["loaded_run_id"]   = run_id
                        st.session_state["loaded_run_meta"] = {
                            "run_id": run_id, "timestamp": ts,
                            "file_name": fname, "total": total, "summary": summary,
                        }
                        if doc.get("poc_records"):
                            st.session_state["df_pocs"] = pd.DataFrame(doc["poc_records"])
                        st.rerun()
            with col_del:
                if st.button("✕", key=f"del_{run_id}"):
                    delete_run_by_id(run_id)
                    for key in ["df_results", "df_pocs", "loaded_run_id", "loaded_run_meta"]:
                        if st.session_state.get("loaded_run_id") == run_id:
                            st.session_state.pop(key, None)
                    st.rerun()


# ── MAIN ──────────────────────────────────────────────────────────────────────
def main():
    render_sidebar()

    db_connected = get_mongo_client() is not None
    db_label     = "ATLAS CONNECTED" if db_connected else "DB OFFLINE"
    db_color     = "#00BF59" if db_connected else "#5a5a5a"

    st.markdown(f"""
    <div class="topnav">
        <div class="topnav-left">
            <div class="topnav-brand"><span class="topnav-dot"></span>EBRYX</div>
            <div class="topnav-divider"></div>
            <div class="topnav-tag">Lead Intelligence + POC Agent</div>
        </div>
        <div class="topnav-right" style="gap:18px;">
            <span style="color:{db_color};font-size:0.62rem;letter-spacing:0.1em;">{db_label}</span>
            <div style="width:1px;height:16px;background:#2a2a2a;"></div>
            <div class="live-dot"></div>
            GROQ LLAMA 3.3 · APOLLO.IO
        </div>
    </div>
    """, unsafe_allow_html=True)

    st.markdown("""
    <div class="hero">
        <div class="hero-bg-text">AGENT</div>
        <div class="hero-label">AI Sales Intelligence + POC Discovery</div>
        <div class="hero-h1">SCORE, RANK &amp;<br><span class="red">FIND YOUR CONTACTS</span></div>
        <p class="hero-p">Upload your prospect list. The agent scores every company with AI,
        then finds relevant Points of Contact via Apollo — all saved to MongoDB Atlas.</p>
    </div>
    """, unsafe_allow_html=True)

    col_l, col_r = st.columns([1, 2.4], gap="small")

    # ── LEFT PANEL ────────────────────────────────────────────────────────────
    with col_l:
        st.markdown("<div style='padding:28px 4px 28px 0;'>", unsafe_allow_html=True)
        st.markdown('<div class="sec-hdr">Input</div>', unsafe_allow_html=True)

        st.markdown("""
        <div class="req-card">
            <div class="req-card-title">Required Columns</div>
            <span class="col-pill">Company Name</span>
            <span class="col-pill">Website</span>
            <div style="margin-top:10px;font-size:0.72rem;color:#3a3a3a;line-height:1.6;">
                Step 1 scores companies with AI. Step 2 finds POCs via Apollo.
            </div>
        </div>
        """, unsafe_allow_html=True)

        uploaded   = st.file_uploader("UPLOAD FILE", type=["xlsx", "xls", "csv"], label_visibility="visible")
        df_input   = None
        run_score  = False
        run_pocs   = False

        if uploaded:
            try:
                df_input = pd.read_csv(uploaded) if uploaded.name.endswith(".csv") else pd.read_excel(uploaded)
                df_input.columns = df_input.columns.str.strip()
                df_input = df_input.dropna(how="all").reset_index(drop=True)

                st.markdown(f"""
                <div style="background:rgba(196,26,26,0.06);border:1px solid rgba(196,26,26,0.2);
                            border-left:2px solid #C41A1A;border-radius:4px;padding:14px 16px;margin:14px 0;">
                    <div style="font-family:'DM Mono',monospace;font-size:0.6rem;color:#FF4040;letter-spacing:0.15em;text-transform:uppercase;margin-bottom:6px;">✓ File Loaded</div>
                    <div style="font-family:'Bebas Neue',sans-serif;font-size:2.4rem;color:#FFFFFF;line-height:1;">{len(df_input)}</div>
                    <div style="font-family:'DM Mono',monospace;font-size:0.62rem;color:#5a5a5a;letter-spacing:0.1em;text-transform:uppercase;">Companies Detected</div>
                </div>
                """, unsafe_allow_html=True)

                st.markdown('<div class="sec-hdr" style="margin-top:18px;">Preview</div>', unsafe_allow_html=True)
                st.dataframe(df_input.head(4), use_container_width=True, height=140)

                st.markdown("<div style='margin-top:18px;'>", unsafe_allow_html=True)
                run_score = st.button("⚡  STEP 1 — SCORE COMPANIES", use_container_width=True)
                st.markdown("</div>", unsafe_allow_html=True)

                if "df_results" in st.session_state and not st.session_state["df_results"].empty:
                    st.markdown("<div style='margin-top:10px;'>", unsafe_allow_html=True)
                    if APOLLO_API_KEY:
                        run_pocs = st.button("🔍  STEP 2 — FIND POCs via APOLLO", use_container_width=True)
                    else:
                        st.markdown("<div style='font-family:DM Mono,monospace;font-size:0.62rem;color:#3a3a3a;padding:10px 0;'>Set APOLLO_API_KEY to enable POC search.</div>", unsafe_allow_html=True)
                    st.markdown("</div>", unsafe_allow_html=True)

            except Exception as e:
                st.error(f"Error: {e}")
        else:
            st.markdown("""
            <div class="up-placeholder">
                <div style="font-size:0.7rem;color:#3a3a3a;font-family:'DM Mono',monospace;letter-spacing:0.1em;line-height:2.2;">
                    DRAG & DROP OR CLICK TO UPLOAD<br>
                    <span style="color:#2a2a2a">.XLSX · .XLS · .CSV</span>
                </div>
            </div>
            """, unsafe_allow_html=True)

        # Apollo title preview
        if APOLLO_API_KEY:
            st.markdown('<div class="sec-hdr" style="margin-top:24px;">Apollo Target Titles</div>', unsafe_allow_html=True)
            pills_html = "".join([
                f'<span style="display:inline-block;background:rgba(41,121,255,0.08);border:1px solid rgba(41,121,255,0.2);color:#6b9fff;padding:3px 9px;border-radius:3px;font-family:DM Mono,monospace;font-size:0.65rem;margin:2px;">{t}</span>'
                for t in TARGET_TITLES[:10]
            ])
            st.markdown(f"""
            <div style="background:var(--black-3);border:1px solid var(--border);border-radius:6px;padding:14px 16px;">
                {pills_html}
                <div style="font-size:0.65rem;color:#3a3a3a;margin-top:8px;font-family:DM Mono,monospace;">+ {len(TARGET_TITLES)-10} more titles</div>
            </div>
            """, unsafe_allow_html=True)

        if "loaded_run_meta" in st.session_state:
            meta = st.session_state["loaded_run_meta"]
            s    = meta["summary"]
            st.markdown(f"""
            <div style="margin-top:24px;">
                <div class="sec-hdr">Loaded Run</div>
                <div class="audit-card">
                    <div class="audit-row"><span class="audit-key">Run ID</span><span class="audit-val">{meta['run_id']}</span></div>
                    <div class="audit-row"><span class="audit-key">Timestamp</span><span class="audit-val">{meta['timestamp']}</span></div>
                    <div class="audit-row"><span class="audit-key">File</span><span class="audit-val" style="max-width:160px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">{meta['file_name']}</span></div>
                    <div class="audit-row"><span class="audit-key">Companies</span><span class="audit-val">{meta['total']}</span></div>
                    <div style="margin-top:8px;display:flex;gap:5px;flex-wrap:wrap;">
                        <span class="rpill vh">{s.get('very_high',0)} VH</span>
                        <span class="rpill hi">{s.get('high',0)} HI</span>
                        <span class="rpill med">{s.get('medium',0)} MED</span>
                        <span class="rpill lo">{s.get('low',0)} LO</span>
                    </div>
                </div>
            </div>
            """, unsafe_allow_html=True)

        st.markdown("</div>", unsafe_allow_html=True)

    # ── RIGHT PANEL ───────────────────────────────────────────────────────────
    with col_r:
        st.markdown("<div style='padding:28px 0 28px 16px;'>", unsafe_allow_html=True)

        # ── Run scoring ──
        if run_score and df_input is not None:
            st.markdown('<div class="sec-hdr">Scoring</div>', unsafe_allow_html=True)
            prog   = st.progress(0)
            status = st.empty()
            df_res = score_all(df_input, prog, status)
            st.session_state["df_results"] = df_res
            st.session_state.pop("df_pocs",         None)
            st.session_state.pop("loaded_run_id",   None)
            st.session_state.pop("loaded_run_meta", None)

            if not df_res.empty and db_connected:
                try:
                    run_id, oid = save_run(uploaded.name, df_input, df_res)
                    st.success(f"✓ Saved to Atlas  ·  Run ID: {run_id}")
                except Exception as e:
                    st.warning(f"Scoring complete but MongoDB save failed: {e}")

        # ── Run POC search ──
        if run_pocs and "df_results" in st.session_state:
            st.markdown('<div class="sec-hdr">POC Discovery</div>', unsafe_allow_html=True)
            prog2   = st.progress(0)
            status2 = st.empty()
            df_pocs = find_all_pocs(st.session_state["df_results"], prog2, status2)
            st.session_state["df_pocs"] = df_pocs

            # Update MongoDB run with POC data
            if db_connected and "loaded_run_id" not in st.session_state:
                try:
                    run_id, _ = save_run(
                        uploaded.name if uploaded else "unknown",
                        df_input if df_input is not None else pd.DataFrame(),
                        st.session_state["df_results"],
                        df_pocs
                    )
                    st.success(f"✓ POCs saved to Atlas  ·  Run ID: {run_id}")
                except Exception as e:
                    st.warning(f"POC search complete but MongoDB save failed: {e}")

        # ── Empty state ──
        if "df_results" not in st.session_state:
            st.markdown("""
            <div class="empty-st">
                <div class="empty-icon">[ _ ]</div>
                <div class="empty-title">NO DATA YET</div>
                <div class="empty-sub">Upload a file and run Step 1 to score, then Step 2 to find POCs. Or load a past run from the sidebar.</div>
            </div>
            """, unsafe_allow_html=True)

        else:
            df_r = st.session_state["df_results"]

            if not df_r.empty:
                # ── Tabs: Scoring / POCs ──
                tab1, tab2 = st.tabs(["📊  Scoring Results", "👤  POC Contacts"])

                with tab1:
                    st.markdown('<div class="sec-hdr">Company Scores</div>', unsafe_allow_html=True)

                    t  = len(df_r)
                    vh = len(df_r[df_r["index_score"] >= 40])
                    hi = len(df_r[(df_r["index_score"] >= 30) & (df_r["index_score"] < 40)])
                    md = len(df_r[(df_r["index_score"] >= 20) & (df_r["index_score"] < 30)])
                    lo = len(df_r[df_r["index_score"] < 20])

                    st.markdown(f"""
                    <div class="metrics-row">
                        <div class="met-card c-total"><div class="met-num" style="color:#ffffff">{t}</div><div class="met-lbl">Total</div></div>
                        <div class="met-card c-vh"><div class="met-num" style="color:#FF4040">{vh}</div><div class="met-lbl">Very High</div></div>
                        <div class="met-card c-high"><div class="met-num" style="color:#FF8C00">{hi}</div><div class="met-lbl">High</div></div>
                        <div class="met-card c-med"><div class="met-num" style="color:#A0A0A0">{md}</div><div class="met-lbl">Medium</div></div>
                        <div class="met-card c-low"><div class="met-num" style="color:#3a3a3a">{lo}</div><div class="met-lbl">Low</div></div>
                    </div>
                    """, unsafe_allow_html=True)

                    f1, f2 = st.columns([2, 1])
                    with f1:
                        pf = st.multiselect("FILTER BY PRIORITY", ["Very High", "High", "Medium", "Low"], default=["Very High", "High", "Medium", "Low"])
                    with f2:
                        sb = st.selectbox("SORT BY", ["index_score", "strategic_fit", "revenue_potential", "regulatory_pressure", "cybersecurity_criticality", "value_add"], format_func=lambda x: x.replace("_", " ").upper())

                    df_d  = df_r[df_r["priority"].isin(pf)].sort_values(sb, ascending=False).reset_index(drop=True)
                    cols  = ["company_name", "industry", "region", "employee_size", "strategic_fit", "revenue_potential", "regulatory_pressure", "cybersecurity_criticality", "value_add", "index_score", "priority"]
                    avail = [c for c in cols if c in df_d.columns]

                    st.dataframe(
                        df_d[avail].rename(columns={
                            "company_name": "Company", "industry": "Industry", "region": "Region",
                            "employee_size": "Headcount", "strategic_fit": "S.Fit",
                            "revenue_potential": "Revenue", "regulatory_pressure": "Reg.",
                            "cybersecurity_criticality": "Cyber", "value_add": "Value",
                            "index_score": "Score", "priority": "Priority",
                        }),
                        use_container_width=True, height=280
                    )

                    # Download buttons
                    d1, d2 = st.columns(2)
                    with d1:
                        df_pocs_dl = st.session_state.get("df_pocs")
                        excel_data = export_excel(df_r, df_pocs_dl)
                        label = "↓  DOWNLOAD FULL REPORT (+ POCs)" if df_pocs_dl is not None else "↓  DOWNLOAD SCORED EXCEL"
                        st.download_button(label=label, data=excel_data, file_name="ebryx_scored_leads.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
                    with d2:
                        if st.session_state.get("df_pocs") is not None and not st.session_state["df_pocs"].empty:
                            csv_data = export_poc_csv(st.session_state["df_pocs"])
                            st.download_button(label="↓  DOWNLOAD POCs CSV", data=csv_data, file_name="ebryx_pocs.csv", mime="text/csv", use_container_width=True)

                    # Company deep-dive
                    st.markdown('<div class="sec-hdr" style="margin-top:16px;">Company Deep-Dive</div>', unsafe_allow_html=True)

                    for _, row in df_d.iterrows():
                        score    = row.get("index_score", 0)
                        priority = row.get("priority", "N/A")
                        company  = row.get("company_name", "N/A")

                        with st.expander(f"  {company}   ·   {score}/50   ·   {priority}"):
                            d1, d2, d3, d4 = st.columns(4)
                            for col_obj, lbl, val in [
                                (d1, "Industry",  row.get("industry", "—")),
                                (d2, "Revenue",   row.get("company_revenue", "—")),
                                (d3, "Headcount", row.get("employee_size", "—")),
                                (d4, "Funding",   row.get("funding_stage", "—")),
                            ]:
                                with col_obj:
                                    st.markdown(f'<div class="detail-label">{lbl}</div><div class="detail-value">{val}</div>', unsafe_allow_html=True)

                            st.markdown("<div style='height:14px'></div>", unsafe_allow_html=True)

                            bars = ""
                            for lbl, key in [
                                ("Strategic Fit",     "strategic_fit"),
                                ("Revenue Potential", "revenue_potential"),
                                ("Regulatory Press.", "regulatory_pressure"),
                                ("Cyber Criticality", "cybersecurity_criticality"),
                                ("Value-Add",         "value_add"),
                            ]:
                                v   = row.get(key, 0)
                                pct = (v / 10) * 100
                                c   = score_color_ui(v)
                                bars += f'<div class="sb-row"><span class="sb-lbl">{lbl}</span><div class="sb-track"><div class="sb-fill" style="width:{pct}%;background:{c};"></div></div><span class="sb-val" style="color:{c}">{v}</span></div>'

                            st.markdown(f'<div style="background:var(--black-3);border:1px solid var(--border);border-top:1px solid var(--border-red);border-radius:4px;padding:16px 20px;margin-bottom:12px;">{bars}</div>', unsafe_allow_html=True)

                            r1, r2 = st.columns(2)
                            with r1:
                                st.markdown(f'<div class="rationale-box"><b style="font-size:0.62rem;color:#3a3a3a;letter-spacing:0.15em;text-transform:uppercase;font-family:DM Mono,monospace;">Rationale</b><br><br>{row.get("rationale","—")}</div>', unsafe_allow_html=True)
                            with r2:
                                st.markdown(f'<div class="action-box"><b style="font-size:0.62rem;color:#C41A1A;letter-spacing:0.15em;text-transform:uppercase;font-family:DM Mono,monospace;">Sales Action</b><br><br>{row.get("sales_action","—")}</div>', unsafe_allow_html=True)

                # ── Tab 2: POC Contacts ──
                with tab2:
                    df_p = st.session_state.get("df_pocs")

                    if df_p is None or df_p.empty:
                        st.markdown("""
                        <div class="empty-st" style="padding:60px 40px;">
                            <div class="empty-icon" style="font-size:3rem;">🔍</div>
                            <div class="empty-title">NO POCs YET</div>
                            <div class="empty-sub">Run Step 2 — Find POCs via Apollo to populate this tab.</div>
                        </div>
                        """, unsafe_allow_html=True)
                    else:
                        total_pocs     = len(df_p[df_p["poc_name"] != "No POCs found"])
                        companies_with = df_p[df_p["poc_name"] != "No POCs found"]["company_name"].nunique()
                        companies_none = df_p[df_p["poc_name"] == "No POCs found"]["company_name"].nunique()

                        st.markdown('<div class="sec-hdr">POC Summary</div>', unsafe_allow_html=True)

                        m1, m2, m3 = st.columns(3)
                        for col_obj, num, label, color in [
                            (m1, total_pocs,     "Total POCs",         "#ffffff"),
                            (m2, companies_with, "Companies Matched",  "#FF4040"),
                            (m3, companies_none, "No POCs Found",      "#3a3a3a"),
                        ]:
                            with col_obj:
                                st.markdown(f"""
                                <div style="background:var(--black-2);border:1px solid var(--border);border-radius:6px;padding:16px;text-align:center;">
                                    <div style="font-family:'Bebas Neue',sans-serif;font-size:2rem;color:{color};">{num}</div>
                                    <div style="font-family:'DM Mono',monospace;font-size:0.58rem;color:var(--grey-3);letter-spacing:0.15em;text-transform:uppercase;">{label}</div>
                                </div>""", unsafe_allow_html=True)

                        st.markdown("<div style='height:16px'></div>", unsafe_allow_html=True)
                        st.markdown('<div class="sec-hdr">POC Table</div>', unsafe_allow_html=True)

                        poc_display = df_p[df_p["poc_name"] != "No POCs found"][[
                            "company_name", "priority", "index_score",
                            "poc_name", "poc_title", "poc_seniority",
                            "poc_email", "poc_phone", "poc_city"
                        ]].rename(columns={
                            "company_name": "Company", "priority": "Priority", "index_score": "Score",
                            "poc_name": "Name", "poc_title": "Title", "poc_seniority": "Seniority",
                            "poc_email": "Email", "poc_phone": "Phone", "poc_city": "City",
                        })

                        st.dataframe(poc_display, use_container_width=True, height=320)

                        d1, d2 = st.columns(2)
                        with d1:
                            excel_full = export_excel(df_r, df_p)
                            st.download_button(label="↓  DOWNLOAD FULL EXCEL (2 SHEETS)", data=excel_full, file_name="ebryx_full_report.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
                        with d2:
                            csv_data = export_poc_csv(df_p)
                            st.download_button(label="↓  DOWNLOAD POCs CSV", data=csv_data, file_name="ebryx_pocs.csv", mime="text/csv", use_container_width=True)

                        # POC cards by company
                        st.markdown('<div class="sec-hdr" style="margin-top:20px;">POC Cards by Company</div>', unsafe_allow_html=True)

                        for company in df_p["company_name"].unique():
                            company_pocs = df_p[(df_p["company_name"] == company) & (df_p["poc_name"] != "No POCs found")]
                            poc_count    = len(company_pocs)
                            score_row    = df_r[df_r["company_name"] == company]
                            score        = score_row["index_score"].values[0] if len(score_row) else 0
                            priority     = score_row["priority"].values[0] if len(score_row) else "N/A"

                            with st.expander(f"  {company}   ·   {score}/50   ·   {priority}   ·   {poc_count} POC(s)"):
                                if poc_count == 0:
                                    st.markdown("<div style='font-family:DM Mono,monospace;font-size:0.72rem;color:#3a3a3a;padding:8px 0;'>No POCs found on Apollo.</div>", unsafe_allow_html=True)
                                else:
                                    card_cols = st.columns(min(poc_count, 3))
                                    for pi, (_, poc) in enumerate(company_pocs.reset_index(drop=True).iterrows()):
                                        with card_cols[pi % 3]:
                                            email_line = f'📧 {poc["poc_email"]}' if poc.get("poc_email") else "📧 Not available"
                                            phone_line = f'📞 {poc["poc_phone"]}<br>' if poc.get("poc_phone") else ""
                                            city_line  = f'📍 {poc["poc_city"]}<br>' if poc.get("poc_city") else ""
                                            li_line    = f'<a href="{poc["poc_linkedin"]}" style="color:#6b9fff;font-size:0.72rem;" target="_blank">LinkedIn ↗</a>' if poc.get("poc_linkedin") else ""
                                            st.markdown(f"""
                                            <div class="poc-card">
                                                <div class="poc-name">{poc['poc_name']}</div>
                                                <div class="poc-title">{poc['poc_title']}</div>
                                                <div class="poc-detail">
                                                    {email_line}<br>
                                                    {phone_line}{city_line}{li_line}
                                                </div>
                                            </div>
                                            """, unsafe_allow_html=True)

        st.markdown("</div>", unsafe_allow_html=True)


if __name__ == "__main__":
    main()
