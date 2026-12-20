"""
Job Search Agent - Streamlit edition (single file)
Port of the Job-search-email-system project: job scanner, tracker, fit check,
resume tailor, cover letter, outreach drafter and email digest.

Run locally :  streamlit run app.py
Deploy      :  push app.py + requirements.txt to GitHub -> share.streamlit.io
Secrets (optional, .streamlit/secrets.toml or the Cloud "Secrets" box):
    GOOGLE_API_KEY = "..."
    SMTP_EMAIL     = "you@gmail.com"
    SMTP_PASSWORD  = "gmail-app-password"
"""
import io
import json
import re
import smtplib
import urllib.parse
from concurrent.futures import ThreadPoolExecutor
import xml.etree.ElementTree as ET
from datetime import datetime
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from html import escape, unescape

import pandas as pd
import requests
import streamlit as st
from bs4 import BeautifulSoup

st.set_page_config(page_title="Job Search Agent", page_icon="🎯", layout="wide")

COLUMNS = ["Company", "Role", "Role link", "Status", "HR contact", "Notes"]
STATUSES = ["Not Contacted", "In progress", "Applied", "Rejected"]
GEMINI_URL = "https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent"
UA = {"User-Agent": "Mozilla/5.0 (JobSearchAgent/1.0)"}


# ───────────────────────── helpers ─────────────────────────
def secret(name, default=""):
    try:
        return st.secrets.get(name, default)
    except Exception:
        return default


def norm_url(url):
    u = str(url or "").strip().lower()
    u = re.sub(r"^https?://(www\.)?", "", u)
    return u.split("?")[0].split("#")[0].rstrip("/")


def empty_tracker():
    return pd.DataFrame(columns=COLUMNS)


def clean_tracker(df):
    df = df.copy()
    for c in COLUMNS:
        if c not in df.columns:
            df[c] = ""
    df = df[COLUMNS].fillna("").astype(str)
    df = df[(df["Company"].str.strip() != "") | (df["Role link"].str.strip() != "")]
    df["Status"] = df["Status"].replace({"done": "Applied", "": "Not Contacted"})
    return df.reset_index(drop=True)


def read_tracker_xlsx(file):
    import openpyxl
    wb = openpyxl.load_workbook(file, data_only=False)
    rows = []
    for ws in wb.worksheets:
        for r in ws.iter_rows(min_row=2, values_only=True):
            r = list(r) + [None] * 6
            company, role, link, status, hr, notes = [("" if v is None else str(v).strip()) for v in r[:6]]
            m = re.search(r'HYPERLINK\(\s*"([^"]+)"', link, re.I)
            link = m.group(1) if m else link
            if company and (role or link):  # skips section-header rows
                rows.append([company, role, link, status, hr, notes])
    return clean_tracker(pd.DataFrame(rows, columns=COLUMNS))


def tracker_to_xlsx(df):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        df.to_excel(w, index=False, sheet_name="Job Applications")
    return buf.getvalue()


def text_to_docx(text, title=None):
    from docx import Document
    doc = Document()
    if title:
        doc.add_heading(title, level=1)
    for line in text.splitlines():
        line = line.rstrip()
        if line.startswith("#"):
            doc.add_heading(line.lstrip("# ").strip(), level=2)
        elif line.strip().startswith(("- ", "* ", "• ")):
            doc.add_paragraph(line.strip()[2:], style="List Bullet")
        elif line.strip():
            doc.add_paragraph(line.strip().replace("**", ""))
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def read_resume(file):
    name = file.name.lower()
    data = file.getvalue()
    if name.endswith(".docx"):
        from docx import Document
        return "\n".join(p.text.strip() for p in Document(io.BytesIO(data)).paragraphs if p.text.strip())
    if name.endswith(".pdf"):
        from pypdf import PdfReader
        return "\n".join((p.extract_text() or "") for p in PdfReader(io.BytesIO(data)).pages)
    return data.decode("utf-8", errors="ignore")


def fetch_job_description(url):
    try:
        r = requests.get(url, headers=UA, timeout=15)
        if r.status_code != 200:
            return ""
        soup = BeautifulSoup(r.text, "html.parser")
        for s in soup.find_all("script", type="application/ld+json"):
            try:
                d = json.loads(s.string or "")
                d = d[0] if isinstance(d, list) else d
                if isinstance(d, dict) and len(d.get("description", "")) > 100:
                    return BeautifulSoup(d["description"], "html.parser").get_text(" ", strip=True)[:5000]
            except Exception:
                pass
        for t in soup(["script", "style", "nav", "footer", "header"]):
            t.decompose()
        return soup.get_text(" ", strip=True)[:5000]
    except Exception:
        return ""


def gemini(prompt, key, json_mode=False, temperature=0.3, max_tokens=4096):
    if not key:
        raise ValueError("Add your Gemini API key in the sidebar first.")
    cfg = {"temperature": temperature, "maxOutputTokens": max_tokens,
           "thinkingConfig": {"thinkingBudget": 0}}
    if json_mode:
        cfg["responseMimeType"] = "application/json"
    payload = {"contents": [{"parts": [{"text": prompt}]}], "generationConfig": cfg}
    import time
    last = None
    for attempt in range(3):
        try:
            r = requests.post(GEMINI_URL, params={"key": key}, json=payload, timeout=60)
            if r.status_code in (429, 500, 503) and attempt < 2:
                time.sleep(2 * (attempt + 1))
                continue
            r.raise_for_status()
            return r.json()["candidates"][0]["content"]["parts"][0]["text"]
        except Exception as e:
            last = e
            time.sleep(1)
    raise RuntimeError(f"Gemini request failed: {last}")


def parse_json(text):
    text = re.sub(r"^```(?:json)?|```$", "", text.strip(), flags=re.M).strip()
    m = re.search(r"(\[.*\]|\{.*\})", text, re.S)
    return json.loads(m.group(1) if m else text)


def profile_block():
    p = st.session_state.profile
    return (f"Name: {p['name']}\nLocation: {p['location']}\nBackground: {p['background']}\n"
            f"Years of experience: {p['years']}\nDomain: {p['domain']}\nProof point: {p['proof']}")


# ───────────────────────── job sources ─────────────────────────
@st.cache_data(ttl=3600, show_spinner=False)
def fetch_remoteok():
    d = requests.get("https://remoteok.com/api", headers=UA, timeout=20).json()
    return [dict(company=i.get("company", ""), title=i.get("position", ""), url=i.get("url", ""),
                 source="RemoteOK", location=i.get("location") or "Remote",
                 tags=", ".join(i.get("tags", [])), posted=(i.get("date") or "")[:10]) for i in d[1:]]


@st.cache_data(ttl=3600, show_spinner=False)
def fetch_remotive(queries):
    out, seen = [], set()
    for q in queries:
        d = requests.get("https://remotive.com/api/remote-jobs", params={"search": q, "limit": 30},
                         headers=UA, timeout=20).json()
        for i in d.get("jobs", []):
            if i["url"] in seen:
                continue
            seen.add(i["url"])
            out.append(dict(company=i.get("company_name", ""), title=i.get("title", ""), url=i["url"],
                            source="Remotive", location=i.get("candidate_required_location", "Remote"),
                            tags=i.get("category", ""), posted=(i.get("publication_date") or "")[:10]))
    return out


@st.cache_data(ttl=3600, show_spinner=False)
def fetch_arbeitnow():
    out = []
    for p in (1, 2, 3):
        d = requests.get(f"https://www.arbeitnow.com/api/job-board-api?page={p}", headers=UA, timeout=20).json()
        for i in d.get("data", []):
            if i.get("remote"):
                out.append(dict(company=i.get("company_name", ""), title=i.get("title", ""), url=i.get("url", ""),
                                source="Arbeitnow", location=i.get("location", "Remote"),
                                tags=", ".join(i.get("tags", [])), posted=str(i.get("created_at", ""))[:10]))
    return out


@st.cache_data(ttl=3600, show_spinner=False)
def fetch_jobicy():
    d = requests.get("https://jobicy.com/api/v2/remote-jobs", params={"count": 100},
                     headers=UA, timeout=20).json()
    out = []
    for i in d.get("jobs", []):
        jt = i.get("jobType") or ""
        geo = re.sub(r"\s+", " ", i.get("jobGeo") or "").strip()
        out.append(dict(company=unescape(i.get("companyName", "")), title=unescape(i.get("jobTitle", "")),
                        url=i.get("url", ""), source="Jobicy",
                        location=f"Remote from {geo}",
                        tags=", ".join(jt) if isinstance(jt, list) else jt, posted=(i.get("pubDate") or "")[:10]))
    return out


@st.cache_data(ttl=3600, show_spinner=False)
def fetch_wwr():
    out = []
    for feed in ("remote-jobs", "categories/remote-back-end-programming-jobs",
                 "categories/remote-full-stack-programming-jobs", "categories/remote-product-jobs"):
        try:
            r = requests.get(f"https://weworkremotely.com/{feed}.rss", headers=UA, timeout=20)
            for it in ET.fromstring(r.content).iter("item"):
                raw = (it.findtext("title") or "")
                company, _, title = raw.partition(": ")
                out.append(dict(company=company, title=title or raw, url=it.findtext("link") or "",
                                source="WeWorkRemotely", location=it.findtext("region") or "Remote",
                                tags=it.findtext("category") or "", posted=""))
        except Exception:
            continue
    return out


# ───────────────────────── India sources ─────────────────────────
CITIES = ["Bengaluru", "Chennai", "Hyderabad", "Mumbai", "Pune", "Delhi", "Gurugram", "Noida", "Kolkata",
          "Ahmedabad", "Coimbatore", "Kochi", "Jaipur", "Indore", "Chandigarh", "Thiruvananthapuram",
          "Nagpur", "Lucknow", "Bhubaneswar", "Visakhapatnam"]
DAYS_TO_JSEARCH = lambda d: "today" if d <= 1 else "3days" if d <= 3 else "week" if d <= 7 else "month"


def _linkedin_one(kw, city, days, page):
    try:
        r = requests.get("https://www.linkedin.com/jobs-guest/jobs/api/seeMoreJobPostings/search",
                         params={"keywords": kw, "location": f"{city}, India" if city != "India" else "India",
                                 "f_TPR": f"r{days * 86400}", "start": page * 25, "sort": "DD"},
                         headers={**UA, "Accept-Language": "en-US,en;q=0.9"}, timeout=20)
        if r.status_code != 200:
            return []
        out = []
        for li in BeautifulSoup(r.text, "html.parser").find_all("li"):
            a = li.select_one("a.base-card__full-link")
            t = li.select_one(".base-search-card__title")
            if not a or not t:
                continue
            c = li.select_one(".base-search-card__subtitle")
            l = li.select_one(".job-search-card__location")
            d = li.find("time")
            out.append(dict(company=c.get_text(strip=True) if c else "", title=t.get_text(strip=True),
                            url=a["href"].split("?")[0], source="LinkedIn",
                            location=l.get_text(strip=True) if l else city, tags="",
                            posted=(d.get("datetime", "") if d else "")))
        return out
    except Exception:
        return []


@st.cache_data(ttl=1800, show_spinner=False)
def fetch_linkedin_india(kws, cities, days, pages):
    tasks = [(k, c, days, p) for k in kws for c in cities for p in range(pages)]
    with ThreadPoolExecutor(max_workers=8) as ex:
        res = list(ex.map(lambda a: _linkedin_one(*a), tasks))
    return [j for r in res for j in r]


@st.cache_data(ttl=1800, show_spinner=False)
def fetch_jsearch(kws, cities, days, pages, key):
    """RapidAPI JSearch: Google-for-Jobs aggregator (LinkedIn, Indeed, Naukri, Glassdoor, Foundit...)."""
    def one(a):
        k, c, p = a
        try:
            r = requests.get("https://jsearch.p.rapidapi.com/search",
                             params={"query": f"{k} jobs in {c}, India" if c != "India" else f"{k} jobs in India",
                                     "page": p + 1, "num_pages": 1, "country": "in",
                                     "date_posted": DAYS_TO_JSEARCH(days)},
                             headers={"X-RapidAPI-Key": key, "X-RapidAPI-Host": "jsearch.p.rapidapi.com"}, timeout=30)
            if r.status_code != 200:
                return []
            return [dict(company=i.get("employer_name") or "", title=i.get("job_title") or "",
                         url=i.get("job_apply_link") or "", source=i.get("job_publisher") or "JSearch",
                         location=", ".join(x for x in [i.get("job_city"), i.get("job_state")] if x) or c,
                         tags=i.get("job_employment_type") or "",
                         posted=(i.get("job_posted_at_datetime_utc") or "")[:10]) for i in r.json().get("data", [])]
        except Exception:
            return []
    tasks = [(k, c, p) for k in kws for c in cities for p in range(pages)]
    with ThreadPoolExecutor(max_workers=6) as ex:
        return [j for r in ex.map(one, tasks) for j in r]


@st.cache_data(ttl=1800, show_spinner=False)
def fetch_adzuna(kws, cities, days, pages, app_id, app_key):
    def one(a):
        k, c, p = a
        try:
            r = requests.get(f"https://api.adzuna.com/v1/api/jobs/in/search/{p + 1}",
                             params={"app_id": app_id, "app_key": app_key, "what": k, "results_per_page": 50,
                                     "where": "" if c == "India" else c, "max_days_old": days,
                                     "sort_by": "date", "content-type": "application/json"}, timeout=25)
            if r.status_code != 200:
                return []
            return [dict(company=(i.get("company") or {}).get("display_name", ""), title=i.get("title", ""),
                         url=i.get("redirect_url", ""), source="Adzuna",
                         location=(i.get("location") or {}).get("display_name", c), tags="",
                         posted=(i.get("created") or "")[:10]) for i in r.json().get("results", [])]
        except Exception:
            return []
    tasks = [(k, c, p) for k in kws for c in cities for p in range(pages)]
    with ThreadPoolExecutor(max_workers=6) as ex:
        return [j for r in ex.map(one, tasks) for j in r]


@st.cache_data(ttl=1800, show_spinner=False)
def fetch_naukri(kws, cities, pages):
    """Best effort: Naukri blocks many cloud IPs, so this may return nothing (use JSearch for Naukri)."""
    out = []
    h = {**UA, "appid": "109", "systemid": "109", "Accept": "application/json", "clientid": "d3skt0p"}
    for k in kws[:3]:
        for p in range(1, pages + 1):
            try:
                r = requests.get("https://www.naukri.com/jobapi/v3/search",
                                 params={"noOfResults": 50, "urlType": "search_by_keyword", "searchType": "adv",
                                         "keyword": k, "pageNo": p, "k": k, "seoKey": f"{k}-jobs", "src": "jobsearchDesk"},
                                 headers=h, timeout=20)
                if r.status_code != 200:
                    return out
                for i in r.json().get("jobDetails", []):
                    loc = next((x.get("label", "") for x in i.get("placeholders", []) if x.get("type") == "location"), "India")
                    out.append(dict(company=i.get("companyName", ""), title=i.get("title", ""),
                                    url="https://www.naukri.com" + i.get("jdURL", ""), source="Naukri",
                                    location=loc, tags=i.get("tagsAndSkills", ""), posted=""))
            except Exception:
                return out
    return out


def india_search_links(kw, city):
    q, c = urllib.parse.quote_plus(kw), urllib.parse.quote_plus(city)
    slug = re.sub(r"[^a-z0-9]+", "-", kw.lower()).strip("-")
    return {"Naukri": f"https://www.naukri.com/{slug}-jobs-in-{re.sub(r'[^a-z]+', '-', city.lower())}",
            "Indeed": f"https://in.indeed.com/jobs?q={q}&l={c}&fromage=7&sort=date",
            "LinkedIn": f"https://www.linkedin.com/jobs/search/?keywords={q}&location={c}%2C%20India&f_TPR=r604800"}


SOURCES = {"RemoteOK": lambda kw: fetch_remoteok(), "Remotive": lambda kw: fetch_remotive(tuple(kw[:6])),
           "Arbeitnow (EU)": lambda kw: fetch_arbeitnow(), "Jobicy": lambda kw: fetch_jobicy(),
           "WeWorkRemotely": lambda kw: fetch_wwr()}


def filter_jobs(jobs, kws, inc, exc, tracker_urls):
    out, seen = [], set()
    for j in jobs:
        hay = f"{j['title']} {j['tags']}".lower()
        loc = j["location"].lower()
        if kws and not any(k in hay for k in kws):
            continue
        if any(x in loc or x in hay for x in exc):
            continue
        if inc and loc.strip() not in ("", "remote") and not any(i in loc for i in inc):
            continue
        key = norm_url(j["url"])
        if not key or key in seen or key in tracker_urls:
            continue
        seen.add(key)
        out.append(j)
    return out


def score_jobs(jobs, resume, key):
    for start in range(0, len(jobs), 15):
        chunk = jobs[start:start + 15]
        listing = "\n".join(f"{n}. {j['title']} @ {j['company']}" for n, j in enumerate(chunk))
        prompt = (f"Rate how well each job fits this candidate (0-100) using only title and company.\n\n"
                  f"CANDIDATE:\n{resume[:4000]}\n\nJOBS:\n{listing}\n\n"
                  'Return ONLY a JSON array: [{"i":0,"score":72,"reason":"max 10 words"}]')
        try:
            for row in parse_json(gemini(prompt, key, json_mode=True, temperature=0.1)):
                if 0 <= row["i"] < len(chunk):
                    chunk[row["i"]]["fit"] = int(row["score"])
                    chunk[row["i"]]["why"] = row.get("reason", "")
        except Exception as e:
            st.warning(f"Fit scoring failed for a batch: {e}")
    return jobs


# ───────────────────────── email digest ─────────────────────────
def build_digest_html(tracker, jobs):
    h = [f"<h2>🎯 Job Search Report - {datetime.now():%d %b %Y}</h2>"]
    if jobs:
        h.append("<h3>🔥 New jobs</h3><table cellpadding='6' style='border-collapse:collapse;font-family:Arial'>")
        for j in jobs:
            fit = f"{j['fit']}%" if "fit" in j else ""
            h.append(f"<tr style='border-bottom:1px solid #ddd'><td><a href='{escape(j['url'])}'>{escape(j['title'])}</a>"
                     f"<br><small>{escape(j['company'])} · {escape(j['location'])} · {j['source']}</small></td>"
                     f"<td><b>{fit}</b></td></tr>")
        h.append("</table>")
    for status in STATUSES:
        sub = tracker[tracker["Status"] == status]
        if sub.empty:
            continue
        h.append(f"<h3>{status} ({len(sub)})</h3><ul style='font-family:Arial'>")
        for _, r in sub.iterrows():
            link = f"<a href='{escape(r['Role link'])}'>{escape(r['Role'])}</a>" if r["Role link"] else escape(r["Role"])
            hr = f" - HR: {escape(r['HR contact'])}" if r["HR contact"] else ""
            h.append(f"<li><b>{escape(r['Company'])}</b>: {link}{hr}</li>")
        h.append("</ul>")
    return "".join(h)


def send_email(html, sender, password, to, subject, server="smtp.gmail.com", port=587):
    msg = MIMEMultipart("alternative")
    msg["Subject"], msg["From"], msg["To"] = subject, sender, to
    msg.attach(MIMEText(html, "html"))
    with smtplib.SMTP(server, port, timeout=30) as s:
        s.starttls()
        s.login(sender, password)
        s.sendmail(sender, [to], msg.as_string())


# ───────────────────────── state ─────────────────────────
ss = st.session_state
ss.setdefault("tracker", empty_tracker())
ss.setdefault("jobs", [])
ss.setdefault("resume", "")
ss.setdefault("profile", dict(name="", linkedin="", location="", background="a professional",
                              years=3, domain="", proof=""))

# ───────────────────────── sidebar ─────────────────────────
with st.sidebar:
    st.title("🎯 Job Search Agent")
    api_key = st.text_input("Gemini API key", value=secret("GOOGLE_API_KEY"), type="password",
                            help="Free key: aistudio.google.com/apikey")
    with st.expander("India job API keys (more jobs)"):
        rapid_key = st.text_input("RapidAPI key (JSearch)", value=secret("RAPIDAPI_KEY"), type="password",
                                  help="Free tier at rapidapi.com/letscrape-6bRBa3QguO5/api/jsearch. Gives LinkedIn+Indeed+Naukri+Glassdoor results.")
        az_id = st.text_input("Adzuna app id", value=secret("ADZUNA_APP_ID"))
        az_key = st.text_input("Adzuna app key", value=secret("ADZUNA_APP_KEY"), type="password",
                               help="Free at developer.adzuna.com")
    up = st.file_uploader("Your resume (docx / pdf / txt)", type=["docx", "pdf", "txt"])
    if up:
        ss.resume = read_resume(up)
    ss.resume = st.text_area("Resume text", ss.resume, height=140)

    with st.expander("Your profile (used in outreach / letters)"):
        p = ss.profile
        p["name"] = st.text_input("Full name", p["name"])
        p["linkedin"] = st.text_input("LinkedIn URL", p["linkedin"])
        p["location"] = st.text_input("Location", p["location"])
        p["background"] = st.text_input("Short background", p["background"])
        p["years"] = st.number_input("Years of experience", 0, 50, int(p["years"]))
        p["domain"] = st.text_input("Domain expertise", p["domain"])
        p["proof"] = st.text_input("Proof point (e.g. 'built X used by 1M users')", p["proof"])

    st.caption("⚠️ Data lives in this browser session. Download your tracker before closing.")

tabs = st.tabs(["🇮🇳 India jobs", "🔎 Remote jobs", "📋 Tracker", "🎯 Fit check", "📝 Resume tailor",
                "✉️ Cover letter", "🤝 Outreach", "📧 Email digest"])


# ───────────────────────── 0. India jobs ─────────────────────────
with tabs[0]:
    st.subheader("Active job openings across India")
    i1, i2 = st.columns([3, 2])
    ikw = i1.text_input("Roles / keywords (comma separated)", "business analyst, data analyst, mechanical engineer", key="in_kw")
    icities = i2.multiselect("Cities", ["All India"] + CITIES, default=["All India", "Chennai", "Bengaluru", "Hyderabad", "Mumbai", "Pune", "Delhi"])
    j1, j2, j3 = st.columns(3)
    idays = j1.slider("Posted within (days)", 1, 30, 7)
    ipages = j2.slider("Pages per search (more = more jobs, slower)", 1, 4, 2)
    isrc = j3.multiselect("Sources to use", ["LinkedIn (free)", "JSearch (LinkedIn+Indeed+Naukri)", "Adzuna", "Naukri (direct, may be blocked)"],
                          default=["LinkedIn (free)", "JSearch (LinkedIn+Indeed+Naukri)", "Adzuna"])
    iscore = st.checkbox("Score fit with Gemini (first 60 jobs)", key="in_score")
    if st.button("Search India", type="primary"):
        kws = tuple(k.strip() for k in ikw.split(",") if k.strip())
        cts = tuple(("India" if c == "All India" else c) for c in icities) or ("India",)
        raw, notes = [], []
        with st.spinner("Searching job boards... this can take up to a minute"):
            if "LinkedIn (free)" in isrc:
                r = fetch_linkedin_india(kws, cts, idays, ipages); raw += r; notes.append(f"LinkedIn {len(r)}")
            if "JSearch (LinkedIn+Indeed+Naukri)" in isrc:
                if rapid_key:
                    r = fetch_jsearch(kws, cts, idays, ipages, rapid_key); raw += r; notes.append(f"JSearch {len(r)}")
                else:
                    st.info("Add a RapidAPI key in the sidebar to pull Indeed/Naukri/Glassdoor results.")
            if "Adzuna" in isrc:
                if az_id and az_key:
                    r = fetch_adzuna(kws, cts, idays, ipages, az_id, az_key); raw += r; notes.append(f"Adzuna {len(r)}")
                else:
                    st.info("Add Adzuna app id/key in the sidebar to include Adzuna.")
            if "Naukri (direct, may be blocked)" in isrc:
                r = fetch_naukri(kws, cts, ipages); raw += r; notes.append(f"Naukri {len(r)}")
        urls = {norm_url(u) for u in ss.tracker["Role link"]}
        seen, jobs = set(), []
        for j in raw:
            k1, k2 = norm_url(j["url"]), (j["title"].lower(), j["company"].lower(), j["location"].lower())
            if not j["url"] or k1 in urls or k1 in seen or k2 in seen:
                continue
            seen.add(k1); seen.add(k2); jobs.append(j)
        jobs.sort(key=lambda j: j["posted"], reverse=True)
        if iscore and jobs:
            with st.spinner("Scoring fit..."):
                try:
                    jobs = sorted(score_jobs(jobs[:60], ss.resume, api_key), key=lambda j: -j.get("fit", -1)) + jobs[60:]
                except Exception as e:
                    st.error(str(e))
        ss.in_jobs = jobs
        st.success(f"{len(raw)} fetched ({', '.join(notes) or 'none'}) → {len(jobs)} unique new jobs")
        if not jobs:
            st.warning("Nothing came back. LinkedIn may be rate-limiting this server, so add a JSearch or Adzuna key.")

    injobs = ss.get("in_jobs", [])
    if injobs:
        present = sorted({j["source"] for j in injobs})
        f1, f2 = st.columns(2)
        pick = f1.multiselect("Show only sources", present, default=present, key="in_pick")
        hide = f2.multiselect("Hide sources", present, key="in_hide")
        shown = [j for j in injobs if j["source"] in pick and j["source"] not in hide]
        st.caption(f"Showing {len(shown)} of {len(injobs)} jobs")
        if shown:
            df = pd.DataFrame(shown); df.insert(0, "add", False)
            cols = ["add"] + [c for c in ["fit", "title", "company", "location", "source", "posted", "why", "url"] if c in df]
            ed = st.data_editor(df[cols], hide_index=True, width="stretch", height=550, key="in_editor",
                                column_config={"url": st.column_config.LinkColumn("link"),
                                               "add": st.column_config.CheckboxColumn("add", width="small")},
                                disabled=[c for c in cols if c != "add"])
            if st.button("➕ Add ticked jobs to tracker", key="in_add"):
                rows = [[r["company"], r["title"], r["url"], "Not Contacted", "", ""] for _, r in ed[ed["add"]].iterrows()]
                if rows:
                    ss.tracker = clean_tracker(pd.concat([ss.tracker, pd.DataFrame(rows, columns=COLUMNS)], ignore_index=True))
                    st.success(f"Added {len(rows)} job(s).")
            ss.jobs = shown  # feeds the email digest
    with st.expander("🔗 Open Naukri / Indeed / LinkedIn searches directly (always works)"):
        for k in [x.strip() for x in ikw.split(",") if x.strip()]:
            for c in (icities[:6] or ["India"]):
                c = "India" if c == "All India" else c
                L = india_search_links(k, c)
                st.markdown(f"**{k} · {c}** — " + " · ".join(f"[{n}]({u})" for n, u in L.items()))

# ───────────────────────── 1. remote jobs ─────────────────────────
with tabs[1]:
    st.subheader("Remote job scanner")
    c1, c2 = st.columns(2)
    kw_text = c1.text_input("Role keywords (comma separated)", "java, backend, python, data analyst")
    srcs = c2.multiselect("Sources", list(SOURCES), default=list(SOURCES))
    c3, c4 = st.columns(2)
    inc_text = c3.text_input("Location must match any (blank = anything)", "worldwide, anywhere, emea, europe, india, global")
    exc_text = c4.text_input("Exclude", "us only, usa only, us-based, canada only, north america, americas only")
    do_score = st.checkbox("Score fit with Gemini (needs API key + resume)", value=False)

    if st.button("Search", type="primary"):
        kws = [k.strip().lower() for k in kw_text.split(",") if k.strip()]
        inc = [k.strip().lower() for k in inc_text.split(",") if k.strip()]
        exc = [k.strip().lower() for k in exc_text.split(",") if k.strip()]
        raw = []
        with st.spinner("Fetching job boards..."):
            for s in srcs:
                try:
                    raw += SOURCES[s](kws)
                except Exception as e:
                    st.warning(f"{s} failed: {e}")
        urls = {norm_url(u) for u in ss.tracker["Role link"]}
        jobs = filter_jobs(raw, kws, inc, exc, urls)[:150]
        if do_score and jobs:
            with st.spinner("Scoring fit..."):
                try:
                    jobs = score_jobs(jobs[:60], ss.resume, api_key) + jobs[60:]
                except Exception as e:
                    st.error(str(e))
        ss.jobs = sorted(jobs, key=lambda j: -j.get("fit", -1))
        st.success(f"{len(raw)} fetched → {len(ss.jobs)} matching & not already in your tracker")

    if ss.jobs:
        df = pd.DataFrame(ss.jobs)
        df.insert(0, "add", False)
        cols = ["add"] + [c for c in ["fit", "title", "company", "location", "source", "posted", "why", "url"] if c in df]
        edited = st.data_editor(df[cols], hide_index=True, width="stretch", height=500,
                                column_config={"url": st.column_config.LinkColumn("link"),
                                               "add": st.column_config.CheckboxColumn("add", width="small")},
                                disabled=[c for c in cols if c != "add"])
        if st.button("➕ Add ticked jobs to tracker"):
            new = edited[edited["add"]]
            rows = [dict(zip(COLUMNS, [r["company"], r["title"], r["url"], "Not Contacted", "", ""]))
                    for _, r in new.iterrows()]
            if rows:
                ss.tracker = clean_tracker(pd.concat([ss.tracker, pd.DataFrame(rows)], ignore_index=True))
                st.success(f"Added {len(rows)} job(s).")

# ───────────────────────── 2. tracker ─────────────────────────
with tabs[2]:
    st.subheader("Application tracker")
    xl = st.file_uploader("Import existing tracker (.xlsx)", type=["xlsx"], key="trk_up")
    if xl and st.button("Load file into tracker"):
        ss.tracker = read_tracker_xlsx(xl)
        st.success(f"Loaded {len(ss.tracker)} rows.")
    with st.form("add_job"):
        a, b, c = st.columns(3)
        company, role, link = a.text_input("Company"), b.text_input("Role"), c.text_input("Role link")
        d, e = st.columns(2)
        status = d.selectbox("Status", STATUSES)
        hr = e.text_input("HR contact (name / email / LinkedIn)")
        if st.form_submit_button("Add job"):
            if not company:
                st.error("Company is required.")
            elif link and norm_url(link) in {norm_url(u) for u in ss.tracker["Role link"]}:
                st.warning("That link is already in the tracker.")
            else:
                ss.tracker = clean_tracker(pd.concat(
                    [ss.tracker, pd.DataFrame([[company, role, link, status, hr, ""]], columns=COLUMNS)],
                    ignore_index=True))
                st.success("Added.")
    ss.tracker = clean_tracker(st.data_editor(
        ss.tracker, num_rows="dynamic", width="stretch", hide_index=True,
        column_config={"Status": st.column_config.SelectboxColumn(options=STATUSES),
                       "Role link": st.column_config.LinkColumn("Role link")}))
    m1, m2, m3, m4 = st.columns(4)
    for col, s in zip((m1, m2, m3, m4), STATUSES):
        col.metric(s, int((ss.tracker["Status"] == s).sum()))
    st.download_button("⬇️ Download tracker (.xlsx)", tracker_to_xlsx(ss.tracker), "tracker.xlsx")

# ───────────────────────── 3. fit check ─────────────────────────
with tabs[3]:
    st.subheader("Fit check")
    url = st.text_input("Job posting URL", key="fc_url")
    jd_paste = st.text_area("…or paste the job description", height=150, key="fc_jd")
    if st.button("Check fit", type="primary"):
        jd = jd_paste or (fetch_job_description(url) if url else "")
        if not jd:
            st.error("Couldn't read the posting. Paste the description instead.")
        elif not ss.resume:
            st.error("Add your resume in the sidebar.")
        else:
            try:
                prompt = (f"Compare this resume with the job. Be honest.\n\nRESUME:\n{ss.resume[:5000]}\n\n"
                          f"JOB:\n{jd[:5000]}\n\nReturn ONLY JSON: "
                          '{"score":0-100,"verdict":"Strong|Good|Moderate|Weak","matched":["..."],'
                          '"gaps":["..."],"advice":"2 sentences"}')
                r = parse_json(gemini(prompt, api_key, json_mode=True, temperature=0.1))
                st.metric("Fit score", f"{r['score']}%", r["verdict"])
                st.markdown("**Matched:** " + ", ".join(r.get("matched", [])))
                st.markdown("**Gaps:** " + ", ".join(r.get("gaps", [])))
                st.info(r.get("advice", ""))
            except Exception as e:
                st.error(str(e))

# ───────────────────────── 4. resume tailor ─────────────────────────
with tabs[4]:
    st.subheader("Resume tailor")
    t_url = st.text_input("Job posting URL", key="rt_url")
    t_jd = st.text_area("…or paste the job description", height=150, key="rt_jd")
    if st.button("Tailor resume", type="primary"):
        jd = t_jd or (fetch_job_description(t_url) if t_url else "")
        if not jd or not ss.resume:
            st.error("Need a job description and a resume (sidebar).")
        else:
            try:
                prompt = ("You are a resume tailoring assistant. Rewrite the resume for the job below.\n"
                          "RULES: NEVER invent skills, employers, dates, numbers or achievements. Only reorder, "
                          "reword and surface what already exists; mirror the job's keywords where truthful; "
                          "keep it the same length.\n\n"
                          f"RESUME:\n{ss.resume[:6000]}\n\nJOB:\n{jd[:5000]}\n\n"
                          "Output the full tailored resume in plain text with '# ' section headings and '- ' bullets, "
                          "then a line '=====CHANGES=====' then a short bullet list of what you changed and "
                          "any job requirements the candidate genuinely lacks.")
                out = gemini(prompt, api_key, temperature=0.3, max_tokens=8192)
                ss.tailored, _, ss.changes = out.partition("=====CHANGES=====")
            except Exception as e:
                st.error(str(e))
    if ss.get("tailored"):
        st.text_area("Tailored resume", ss.tailored.strip(), height=400)
        st.markdown("**What changed**\n\n" + ss.changes.strip())
        st.download_button("⬇️ Download as .docx", text_to_docx(ss.tailored.strip()), "tailored_resume.docx")

# ───────────────────────── 5. cover letter ─────────────────────────
with tabs[5]:
    st.subheader("Cover letter")
    cc, cr = st.columns(2)
    cl_company, cl_role = cc.text_input("Company", key="cl_c"), cr.text_input("Role", key="cl_r")
    cl_url = st.text_input("Job posting URL", key="cl_u")
    cl_jd = st.text_area("…or paste the job description", height=130, key="cl_j")
    if st.button("Generate cover letter", type="primary"):
        jd = cl_jd or (fetch_job_description(cl_url) if cl_url else "")
        if not jd or not ss.resume:
            st.error("Need a job description and a resume (sidebar).")
        else:
            try:
                prompt = (f"Write a concise, genuine cover letter (max 250 words, 3 short paragraphs) for "
                          f"{cl_role or 'this role'} at {cl_company or 'the company'}.\n"
                          "Paragraph 1: why this role/company. Paragraph 2: 2-3 skills from the resume that match the job, "
                          "with evidence. Paragraph 3: honestly bridge one gap and close with a call to action.\n"
                          "Never invent facts. No clichés. No placeholders except none.\n\n"
                          f"CANDIDATE PROFILE:\n{profile_block()}\n\nRESUME:\n{ss.resume[:5000]}\n\nJOB:\n{jd[:5000]}\n\n"
                          f"Start with 'Dear Hiring Team,' and end with 'Best regards,\\n{ss.profile['name']}'.")
                ss.letter = gemini(prompt, api_key, temperature=0.5)
            except Exception as e:
                st.error(str(e))
    if ss.get("letter"):
        ss.letter = st.text_area("Cover letter (editable)", ss.letter, height=350)
        st.download_button("⬇️ Download as .docx", text_to_docx(ss.letter), "cover_letter.docx")

# ───────────────────────── 6. outreach ─────────────────────────
with tabs[6]:
    st.subheader("LinkedIn / HR outreach drafts")
    applied = ss.tracker[ss.tracker["Status"] == "Applied"]
    if applied.empty:
        st.info("Mark some jobs as **Applied** in the tracker and drafts appear here.")
    p = ss.profile
    for company, grp in applied.groupby("Company"):
        roles = [r for r in grp["Role"] if r]
        hrs = ", ".join(x for x in grp["HR contact"] if x)
        role_txt = roles[0] if len(roles) == 1 else (f"{len(roles)} roles including {roles[0]}" if roles else "open roles")
        short = (f"Hi [Name], I applied for the {role_txt} at {company}.\n"
                 f"{p['years']}+ yrs in {p['domain'] or 'my field'}; I {p['proof'] or 'deliver results'}.\n"
                 f"Open to a short call when suitable, or could you redirect me?\n{p['linkedin']}\n{p['name']}")
        long = (f"Hi [Name],\n\nI recently applied for {role_txt} at {company}. I have {p['years']}+ years in "
                f"{p['domain'] or 'my field'}, and most recently I {p['proof'] or 'delivered strong results'}.\n\n"
                f"I'm based in {p['location']}. Background: {p['linkedin']}\n\n"
                "If you're the right person, I'd be glad to have a short chat. If not, could you point me to "
                "whoever is hiring for this role?\n\nBest regards,\n" + p["name"])
        with st.expander(f"{company}  ({len(grp)} application{'s' if len(grp) > 1 else ''})" + (f" - HR: {hrs}" if hrs else "")):
            st.code(short, language=None)
            st.code(long, language=None)

# ───────────────────────── 7. email digest ─────────────────────────
with tabs[7]:
    st.subheader("Email digest")
    e1, e2 = st.columns(2)
    sender = e1.text_input("Sender Gmail", value=secret("SMTP_EMAIL"))
    pwd = e2.text_input("Gmail App Password", value=secret("SMTP_PASSWORD"), type="password",
                        help="Google Account → Security → 2-Step Verification → App passwords")
    to = st.text_input("Send to", value=sender)
    include_jobs = st.checkbox("Include latest search results", value=True)
    html = build_digest_html(ss.tracker, ss.jobs[:40] if include_jobs else [])
    if hasattr(st, "iframe"):
        st.iframe(html, height=400)
    else:
        st.components.v1.html(html, height=400, scrolling=True)
    if st.button("📧 Send digest now", type="primary"):
        try:
            send_email(html, sender, pwd, to, f"Job Search Report - {datetime.now():%d %b %Y}")
            st.success(f"Sent to {to}")
        except Exception as e:
            st.error(f"Could not send: {e}")
