# automation.py (improved)
import pandas as pd
import requests
from bs4 import BeautifulSoup
from google_search_results import GoogleSearch
import json
import re
import time

# --------------------------
# CONFIG - Replace keys/paths
# --------------------------
HUNTER_API_KEY = "0c9aee25fe0d4b814228c5aac1b7c0f79ca2ae2e"
SERPAPI_KEY = "5804e7bf418a002ec11ba9902f89777290399a0b30bce41c60f5303d57b55dbd"
INPUT_FILE = "strategy/input/companies.xlsx"   # change if needed
OUTPUT_XLSX = "output.xlsx"
OUTPUT_JSON = "output.json"

# optional domain_map for known companies
domain_map = {
    'Google': 'google.com',
    'Meta': 'meta.com',
    'Apple': 'apple.com',
    'Adobe': 'adobe.com',
    'Hubspot': 'hubspot.com',
    'RapidSOS': 'rapidsos.com',
    'PW & Co LLP': 'pwcollp.com',
    'Shipsy': 'shipsy.com',
    # add others if you want exact mapping
}

def company_name_to_domain(name):
    if not isinstance(name, str) or name.strip() == "":
        return ""
    if name in domain_map:
        return domain_map[name]
    # basic fallback: remove spaces, lowercase
    return re.sub(r'[^a-z0-9.-]', '', name.lower().replace(" ", "")) + ".com"

# --------------------------
# Helper: SerpAPI search
# --------------------------
def serpapi_search(query, num=5):
    params = {"engine": "google", "q": query, "num": num, "api_key": SERPAPI_KEY}
    try:
        search = GoogleSearch(params)
        res = search.get_dict()
        time.sleep(0.8)  # polite pause
        return res
    except Exception as e:
        # return empty dict on failure (keeps automation robust)
        print(f"[SerpAPI error] query='{query[:60]}' error={e}")
        return {}

# --------------------------
# Part A: Revenue extraction
# --------------------------
def parse_money_str(s):
    """Parse strings like '1.2 billion', '$500 million' to float (USD)."""
    if not s: 
        return 0.0
    s = s.lower().replace("$", "").replace(",", "").strip()
    try:
        if "billion" in s:
            return float(re.findall(r"[\d\.]+", s)[0]) * 1_000_000_000
        if "million" in s:
            return float(re.findall(r"[\d\.]+", s)[0]) * 1_000_000
        if re.search(r"\d", s):
            return float(re.findall(r"[\d\.]+", s)[0])
    except Exception:
        return 0.0
    return 0.0

def get_company_revenue(company_name):
    """
    Search web snippets for 'revenue' mentions and try to parse numeric amounts.
    Best-effort; returns 0 if not found.
    """
    q = f"{company_name} latest revenue"
    results = serpapi_search(q, num=5)
    for item in results.get("organic_results", []):
        snippet = (item.get("snippet") or "").lower()
        if "revenue" in snippet or "turnover" in snippet:
            # find patterns like $1.2 billion / $500 million / 1200m
            matches = re.findall(r"\$[\d,\.]+\s*(?:million|billion)?|[\d\.]+\s*(?:billion|million)", snippet)
            if matches:
                val = parse_money_str(matches[0])
                if val > 0:
                    return val
    # fallback try company wiki
    wiki_q = f"{company_name} wikipedia revenue"
    wres = serpapi_search(wiki_q, num=3)
    for item in wres.get("organic_results", []):
        snippet = (item.get("snippet") or "").lower()
        matches = re.findall(r"\$[\d,\.]+\s*(?:million|billion)?|[\d\.]+\s*(?:billion|million)", snippet)
        if matches:
            val = parse_money_str(matches[0])
            if val > 0:
                return val
    return 0.0

def assign_tier(revenue):
    if revenue > 1_000_000_000:
        return "Super Platinum"
    elif revenue >= 500_000_000:
        return "Platinum"
    elif revenue >= 100_000_000:
        return "Diamond"
    else:
        return "Gold"

# --------------------------
# Part B: Contact enrichment
# --------------------------
def get_linkedin_profile(full_name, company_name):
    q = f'{full_name} {company_name} site:linkedin.com/in'
    res = serpapi_search(q, num=5)
    org = res.get("organic_results") or []
    for item in org:
        link = item.get("link") or item.get("url")
        if link and "linkedin.com/in" in link:
            return link
    return None

def get_work_email(full_name, company_domain):
    # Use Hunter Email Finder endpoint
    if not company_domain:
        return None
    fn = full_name.split()[0]
    ln = full_name.split()[-1]
    url = f"https://api.hunter.io/v2/email-finder?domain={company_domain}&first_name={fn}&last_name={ln}&api_key={HUNTER_API_KEY}"
    try:
        resp = requests.get(url, timeout=10).json()
        email = resp.get("data", {}).get("email")
        return email
    except Exception as e:
        print(f"[Hunter error] {e}")
        return None

def extract_title_from_text(text):
    """Heuristic regex-based extraction for titles from snippets/pages."""
    if not text:
        return None
    text = re.sub(r'\s+', ' ', text).strip()
    patterns = [
        r'is the ([A-Z][A-Za-z&\-\s/]{2,80}) (?:at|for|in|,|\.)',
        r'is an? ([A-Z][A-Za-z&\-\s/]{2,80}) (?:at|for|in|,|\.)',
        r'([A-Z][A-Za-z&\-\s/]{2,80}) at [A-Z][A-Za-z0-9&\-\s/]{2,80}',
        r'([A-Za-z]{2,80} (?:Manager|Director|Engineer|Officer|Lead|Head|Specialist|Consultant|Analyst|President|Founder|CEO|CFO|CTO|VP))'
    ]
    for pat in patterns:
        m = re.search(pat, text)
        if m:
            cand = m.group(1).strip()
            # Normalize title casing while preserving upper acronyms
            cand = ' '.join([w if w.isupper() else w.capitalize() for w in cand.split()])
            return cand
    # fallback: look for keyword presence and return surrounding phrase
    keywords = ['Director','Manager','Engineer','Officer','Lead','Head','CEO','Founder','CTO','CFO','VP','President','Analyst','Consultant','Specialist']
    for kw in keywords:
        if re.search(r'\b' + re.escape(kw) + r'\b', text, flags=re.I):
            m = re.search(r'([A-Z][\w\s\-/]{0,40}\b' + re.escape(kw) + r'\b[^\n,\.]{0,40})', text)
            if m:
                cand = m.group(1).strip()
                cand = ' '.join([w if w.isupper() else w.capitalize() for w in cand.split()])
                return cand
    return None

def get_job_title(full_name, company_name, company_domain=None):
    # 1) LinkedIn snippet search
    q1 = f'{full_name} {company_name} site:linkedin.com/in'
    r1 = serpapi_search(q1, num=5)
    for item in r1.get("organic_results", []):
        snippet = item.get("snippet", "") or ""
        t = extract_title_from_text(snippet)
        if t:
            return t
    # 2) Company domain 'team'/'leadership' search
    if company_domain:
        q2 = f'"{full_name}" site:{company_domain}'
        r2 = serpapi_search(q2, num=5)
        for item in r2.get("organic_results", []):
            snippet = item.get("snippet", "") or ""
            t = extract_title_from_text(snippet)
            if t:
                return t
            # if result looks like a people/team page, fetch page and parse
            link = item.get("link") or item.get("url")
            if link and any(k in link.lower() for k in ['team','about','leadership','people','management','our-team']):
                try:
                    page = requests.get(link, timeout=8)
                    if page.status_code == 200:
                        txt = BeautifulSoup(page.text, "html.parser").get_text(" ", strip=True)
                        t = extract_title_from_text(txt)
                        if t:
                            return t
                except Exception:
                    pass
    # 3) General web search fallback
    q3 = f'{full_name} "{company_name}"'
    r3 = serpapi_search(q3, num=5)
    for item in r3.get("organic_results", []):
        snippet = item.get("snippet", "") or ""
        t = extract_title_from_text(snippet)
        if t:
            return t
    # final fallback
    return "Title not found (automated search attempted)"

# --------------------------
# Main pipeline
# --------------------------
def load_data():
    df_companies = pd.read_excel(INPUT_FILE, sheet_name="Company")
    df_contacts = pd.read_excel(INPUT_FILE, sheet_name="Contacts")
    return df_companies, df_contacts

def main():
    df_companies, df_contacts = load_data()

    # ensure domain column
    if 'Company Domain' not in df_contacts.columns:
        df_contacts['Company Domain'] = df_contacts['Current Company'].apply(company_name_to_domain)

    print("Part A: revenue + tier...")
    df_companies['Revenue'] = df_companies['Company Name'].apply(get_company_revenue)
    df_companies['Tier'] = df_companies['Revenue'].apply(assign_tier)

    print("Part B: contact enrichment...")
    df_contacts['LinkedIn URL'] = df_contacts.apply(lambda r: get_linkedin_profile(r['Full Name'], r['Current Company']), axis=1)
    df_contacts['Work Email'] = df_contacts.apply(lambda r: get_work_email(r['Full Name'], r['Company Domain']), axis=1)
    df_contacts['Job Title'] = df_contacts.apply(lambda r: get_job_title(r['Full Name'], r['Current Company'], r['Company Domain']), axis=1)

    # cleaning
    df_contacts['Company Domain'] = df_contacts['Company Domain'].astype(str).str.strip()
    df_contacts['Full Name'] = df_contacts['Full Name'].astype(str).str.strip()
    if 'Work Email' in df_contacts.columns:
        df_contacts['Work Email'] = df_contacts['Work Email'].astype(str).str.strip()

    # Save
    with pd.ExcelWriter(OUTPUT_XLSX) as writer:
        df_companies.to_excel(writer, sheet_name='PartA_Companies', index=False)
        df_contacts.to_excel(writer, sheet_name='PartB_Contacts', index=False)

    out = {"PartA": df_companies.to_dict(orient='records'), "PartB": df_contacts.to_dict(orient='records')}
    with open(OUTPUT_JSON, 'w', encoding='utf-8') as f:
        json.dump(out, f, indent=2, ensure_ascii=False)

    print("Done. Outputs:", OUTPUT_XLSX, OUTPUT_JSON)

if __name__ == "__main__":
    main()
