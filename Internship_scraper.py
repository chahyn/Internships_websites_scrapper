"""
Tunisia Internship Scraper  —  v2.2
=====================================
Changes vs v2.1:
  - Searches across ALL computer-science / engineering domains automatically:
      AI, IA, machine learning, deep learning, data science, data engineering,
      NLP, computer vision, dev web, dev mobile, fullstack, backend, frontend,
      cybersecurity, cloud, DevOps, embedded systems, networks, software engineering …
  - Multi-keyword round-robin: every source is hit with ALL domain keywords
  - Tanitjobs   : Playwright (bypasses 403)
  - Indeed      : switched to Playwright (bypasses 403)
  - OptionCarriere: corrected URL pattern
  - Emploi.nat  : SSL verify=False
  - Keejob      : mailto: / javascript: links skipped via _safe_url()
  - Dedup across ALL sources by (company_normalized + title)
  - Results sorted: Summer first → Internship → Check

Install:
    pip install playwright requests beautifulsoup4 openpyxl lxml
    playwright install chromium
"""

from __future__ import annotations

import re
import time
import unicodedata
import random
import urllib3
from datetime import datetime
from typing import Dict, List, Optional, Tuple
from urllib.parse import quote, urljoin

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ══════════════════════════════════════════════════════════════
#  ALL CS / IT / Engineering domain keywords
#  Every scraper will cycle through this list automatically.
# ══════════════════════════════════════════════════════════════

CS_DOMAIN_KEYWORDS = [
    # ── AI / Data ──────────────────────────────────────────────
    "data science",
    "machine learning",
    "deep learning",
    "intelligence artificielle",
    "artificial intelligence",
    "NLP",
    "computer vision",
    "data engineer",
    "data analyst",
    "big data",
    "BI",
    "business intelligence",
    # ── Software / Web / Mobile ────────────────────────────────
    "développeur web",
    "developpeur web",
    "fullstack",
    "full stack",
    "frontend",
    "front end",
    "backend",
    "back end",
    "développeur mobile",
    "developpeur mobile",
    "React",
    "Angular",
    "Node.js",
    "Django",
    "Spring Boot",
    "Flutter",
    # ── Systems / Networks / Security ──────────────────────────
    "cybersécurité",
    "cybersecurity",
    "sécurité informatique",
    "réseau",
    "network",
    "cloud",
    "DevOps",
    "systèmes embarqués",
    "embedded systems",
    "IoT",
    # ── General CS / Engineering ───────────────────────────────
    "informatique",
    "génie logiciel",
    "software engineering",
    "ingénieur informatique",
    "développeur",
    "programmeur",
    "stage informatique",
    "stage ingénieur",
    "PFE informatique",
    "PFE",
]

# Internship-specific terms added to every keyword when building search queries
INTERNSHIP_SUFFIXES = ["stage", "internship", "stagiaire"]

# What makes a listing "confirmed internship"
INTERNSHIP_CONFIRM = [
    "intern", "internship", "stage", "stagiaire", "pfe", "pfa",
    "fin d'études", "fin detudes", "trainee", "apprenti",
    "summer", "été", "ete", "estival",
]

COMPANY_SIZE_CODES = {
    "startup": "B", "small": "C", "sme": "D", "medium": "E",
    "large": "F", "enterprise": "G", "corporate": "H", "giant": "I", "any": None,
}

TN_CITIES = [
    "Tunisia", "Tunis", "Sfax", "Sousse", "Monastir",
    "Bizerte", "Nabeul", "Ariana", "Ben Arous", "La Marsa",
]

USER_AGENTS = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.3 Safari/605.1.15",
    "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/123.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:124.0) Gecko/20100101 Firefox/124.0",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36 Edg/122.0.0.0",
]

REFERERS = [
    "https://www.google.com/",
    "https://www.google.tn/",
    "https://www.bing.com/",
    "https://duckduckgo.com/",
]

# ══════════════════════════════════════════════════════════════
#  Helpers
# ══════════════════════════════════════════════════════════════

def _clean(text: Optional[str]) -> str:
    if not text:
        return ""
    return re.sub(r"\s+", " ", text).strip()


def _normalize_company(name: str) -> str:
    name = name.lower().strip()
    for s in [" sarl"," sa"," llc"," sas"," spa"," snc"," inc"," ltd",
              " s.a"," s.a.r.l"," group"," groupe"," tunisie"," tunisia"]:
        name = name.replace(s, "")
    return unicodedata.normalize("NFKD", name).encode("ascii","ignore").decode().strip()


def _safe_url(href: str, base: str) -> str:
    if not href:
        return ""
    href = href.strip()
    if re.match(r"^(mailto:|javascript:|tel:|#|data:)", href, re.I):
        return ""
    url = urljoin(base, href)
    return url if url.startswith("http") else ""


def _is_internship(title: str, desc: str = "") -> bool:
    return any(k in (title + " " + desc).lower() for k in INTERNSHIP_CONFIRM)


def _is_summer(title: str, desc: str = "") -> bool:
    return any(k in (title + " " + desc).lower()
               for k in ["summer","été","ete","estival","d'été"])


EMAIL_RE    = re.compile(r"[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}")
PHONE_RE    = re.compile(r"(?:\+216|00216)?[\s\-]?[2-9]\d{7}")
HR_RE       = re.compile(
    r"(?:responsable\s*rh|chargé[e]?\s*de\s*recrutement|recruteur|recruiter|"
    r"talent\s*acquisition|hr\s*manager|drh|human\s*resources|ressources\s*humaines)",
    re.I,
)


def _extract_hr(soup: Optional[BeautifulSoup], text: str = "") -> str:
    t      = text or (soup.get_text(" ", strip=True) if soup else "")
    emails = [e for e in dict.fromkeys(EMAIL_RE.findall(t))
              if not any(x in e.lower() for x in ["noreply","example","test@","webmaster"])]
    phones = [re.sub(r"\s+","",p) for p in dict.fromkeys(PHONE_RE.findall(t))]
    hr_name = ""
    if soup:
        for tag in soup.find_all(["div","section","p","span"],
                                 class_=re.compile(r"recruiter|contact|rh|hr", re.I)):
            s = _clean(tag.get_text())
            if HR_RE.search(s):
                hr_name = s[:120]; break
        if not hr_name:
            for p in soup.find_all(["p","li","div"]):
                s = _clean(p.get_text())
                if HR_RE.search(s) and len(s) < 150:
                    hr_name = s; break
    parts = []
    if emails:  parts.append("📧 " + " | ".join(emails[:3]))
    if phones:  parts.append("📞 " + " | ".join(phones[:2]))
    if hr_name: parts.append("👤 " + hr_name[:100])
    return " || ".join(parts)


def _make_entry(*, source, company, job_title, location, job_url,
                company_url="", posted_date="", domain="", company_type="",
                company_size="", hr_contact="", description="", sector="") -> Dict:
    intern = _is_internship(job_title, description)
    summer = _is_summer(job_title, description)
    label  = "✅ Summer" if (intern and summer) else ("✅ Internship" if intern else "🔍 Check")
    return {
        "source":          source,
        "company":         _clean(company),
        "sector":          _clean(sector),
        "domain":          _clean(domain),
        "company_type":    _clean(company_type),
        "company_size":    _clean(company_size),
        "location":        _clean(location),
        "job_title":       _clean(job_title),
        "internship_type": label,
        "internship_url":  job_url if intern else "",
        "job_url":         _clean(job_url),
        "company_url":     _clean(company_url),
        "hr_contact":      _clean(hr_contact),
        "posted_date":     _clean(posted_date),
        "description":     _clean(description)[:300],
        "applied":         "",
        "notes":           "",
        "scraped_at":      datetime.now().strftime("%Y-%m-%d %H:%M"),
    }


def _banner(source: str):
    print(f"\n{'═'*50}")
    print(f"  🔍 Scraping {source} …")
    print(f"{'═'*50}")


def _build_queries(user_kw: str, extra_domains: List[str]) -> List[str]:
    """
    Build a combined, deduplicated query list from:
      1. The user's own keyword (+ stage / internship suffix)
      2. All CS domain keywords (+ stage suffix)
      3. Summer-specific variants
    """
    queries = []

    # User keyword first
    queries.append(user_kw)
    queries.append(f"{user_kw} stage")
    queries.append(f"{user_kw} internship")

    # Summer variants
    queries += ["stage d'été", "stage ete", "summer internship", "stages d'été"]

    # All CS domains
    for kw in CS_DOMAIN_KEYWORDS + extra_domains:
        queries.append(kw)
        queries.append(f"{kw} stage")

    # Generic fallbacks
    queries += ["pfe", "stage", "stagiaire", "pfa"]

    return list(dict.fromkeys(q.strip() for q in queries if q.strip()))


# ══════════════════════════════════════════════════════════════
#  HTTP client  (requests, rotating UA + anti-403)
# ══════════════════════════════════════════════════════════════

class _HttpClient:
    def __init__(self, verify_ssl: bool = True):
        self._verify = verify_ssl
        self.session = requests.Session()
        self._rotate()

    def _rotate(self):
        self.session.headers.update({
            "User-Agent":      random.choice(USER_AGENTS),
            "Accept-Language": "fr-TN,fr;q=0.9,en;q=0.8,ar;q=0.7",
            "Accept":          "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
            "Accept-Encoding": "gzip, deflate, br",
            "Referer":         random.choice(REFERERS),
            "DNT":             "1",
            "Connection":      "keep-alive",
            "Upgrade-Insecure-Requests": "1",
            "Sec-Fetch-Dest":  "document",
            "Sec-Fetch-Mode":  "navigate",
            "Sec-Fetch-Site":  "cross-site",
        })

    def get(self, url: str, retries: int = 3, delay: float = 2.0,
            extra_headers: Optional[Dict] = None) -> Optional[BeautifulSoup]:
        if not url or not url.startswith("http"):
            return None
        self._rotate()
        if extra_headers:
            self.session.headers.update(extra_headers)
        for attempt in range(retries):
            try:
                time.sleep(random.uniform(0.6, 1.8))
                r = self.session.get(url, timeout=20, allow_redirects=True, verify=self._verify)
                if r.status_code == 200:
                    return BeautifulSoup(r.content, "lxml")
                if r.status_code == 403:
                    print(f"   ⚠️  HTTP 403 (attempt {attempt+1}/{retries}): {url[:70]}")
                    self._rotate(); time.sleep(delay * (attempt + 2)); continue
                if r.status_code == 429:
                    time.sleep(delay * (attempt + 1) * 4); continue
                if r.status_code == 404:
                    return None
                print(f"   ⚠️  HTTP {r.status_code}: {url[:80]}")
                return None
            except requests.RequestException as e:
                print(f"   ❌ Request error: {e}")
                time.sleep(delay * (attempt + 1))
        return None

    def get_detail(self, url: str) -> Tuple[Optional[BeautifulSoup], str]:
        if not url or not url.startswith("http"):
            return None, ""
        soup = self.get(url)
        return (soup, soup.get_text(" ", strip=True)) if soup else (None, "")


# ══════════════════════════════════════════════════════════════
#  Keejob  (requests — skip mailto:)
# ══════════════════════════════════════════════════════════════

class KeejobScraper(_HttpClient):
    BASE   = "https://www.keejob.com"
    SEARCH = BASE + "/offres-emploi/"

    def search(self, queries: List[str], max_results: int = 200) -> List[Dict]:
        results:   List[Dict] = []
        seen_urls: set        = set()

        for kw in queries:
            if len(results) >= max_results:
                break
            page = 1
            while len(results) < max_results:
                url  = f"{self.SEARCH}?keywords={quote(kw)}&page={page}"
                print(f"   [Keejob] p{page} '{kw[:40]}'")
                soup = self.get(url, extra_headers={"Referer": self.BASE + "/"})
                if not soup:
                    break

                cards = (
                    soup.find_all("div", class_=re.compile(r"job[-_]?item|offer[-_]?item|annonce|offre", re.I))
                    or soup.select("article.job, li.job-offer, div.job-result")
                    or [c for c in soup.find_all("div") if c.find(["h2","h3"])][:20]
                )
                if not cards:
                    break

                added = 0
                for card in cards:
                    if len(results) >= max_results:
                        break
                    title_el = (card.find(["h2","h3","h4"], class_=re.compile(r"title|poste|job", re.I))
                                or card.find(["h2","h3","h4"]) or card.find("a"))
                    title = _clean(title_el.get_text()) if title_el else ""
                    if not title or len(title) < 4:
                        continue

                    link_el = card.find("a", href=True)
                    job_url = _safe_url(link_el["href"] if link_el else "", self.BASE)
                    if not job_url or job_url in seen_urls:
                        continue
                    seen_urls.add(job_url)

                    company_el = card.find(class_=re.compile(r"company|entreprise|employer|societe", re.I))
                    company    = _clean(company_el.get_text()) if company_el else "N/A"
                    loc_el     = card.find(class_=re.compile(r"location|ville|region|city", re.I))
                    location   = _clean(loc_el.get_text())     if loc_el     else "Tunisia"
                    date_el    = card.find(["time","span"], class_=re.compile(r"date|posted|publi", re.I))
                    posted     = _clean(date_el.get_text())    if date_el    else ""
                    sector_el  = card.find(class_=re.compile(r"sector|secteur|domain|categorie", re.I))
                    sector     = _clean(sector_el.get_text())  if sector_el  else ""

                    hr_contact = description = ""
                    ds, dt = self.get_detail(job_url)
                    if ds:
                        hr_contact  = _extract_hr(ds, dt)
                        body        = ds.find(class_=re.compile(r"description|body|content|detail", re.I))
                        description = _clean(body.get_text())[:300] if body else ""

                    results.append(_make_entry(
                        source="Keejob", company=company, job_title=title,
                        location=location, job_url=job_url, posted_date=posted,
                        description=description, sector=sector, hr_contact=hr_contact,
                    ))
                    added += 1

                if added == 0:
                    break
                page += 1

        print(f"   ➜ {len(results)} results from Keejob")
        return results


# ══════════════════════════════════════════════════════════════
#  Tanitjobs  (Playwright — bypasses 403)
# ══════════════════════════════════════════════════════════════

class TanitjobsScraper:
    BASE   = "https://www.tanitjobs.com"
    SEARCH = BASE + "/jobs/"

    def search(self, queries: List[str], max_results: int = 200) -> List[Dict]:
        try:
            from playwright.sync_api import sync_playwright
        except ImportError:
            print("   ⚠️  Playwright not installed. Skipping Tanitjobs.")
            return []

        results:   List[Dict] = []
        seen_urls: set        = set()

        with sync_playwright() as pw:
            browser = pw.chromium.launch(headless=True, slow_mo=30)
            ctx     = browser.new_context(user_agent=random.choice(USER_AGENTS))
            page    = ctx.new_page()

            for kw in queries:
                if len(results) >= max_results:
                    break
                pg = 1
                while len(results) < max_results:
                    url = f"{self.SEARCH}?search={quote(kw)}&page={pg}"
                    print(f"   [Tanitjobs] p{pg} '{kw[:40]}'")
                    try:
                        page.goto(url, timeout=30_000)
                        page.wait_for_load_state("domcontentloaded", timeout=15_000)
                        time.sleep(1.2)
                        html = page.content()
                    except Exception as e:
                        print(f"   ⚠️  {e}"); break

                    soup  = BeautifulSoup(html, "lxml")
                    cards = (
                        soup.select("div.job-listing, li.job-item, article.job, div.offer, div.job")
                        or soup.find_all("div", class_=re.compile(r"job|offer|listing", re.I))[:30]
                    )
                    if not cards:
                        break

                    added = 0
                    for card in cards:
                        if len(results) >= max_results:
                            break
                        title_el = (card.find(["h2","h3","h4"], class_=re.compile(r"title|poste", re.I))
                                    or card.find(["h2","h3","h4"]) or card.find("a"))
                        title = _clean(title_el.get_text()) if title_el else ""
                        if not title or len(title) < 4:
                            continue

                        link_el = card.find("a", href=True)
                        job_url = _safe_url(link_el["href"] if link_el else "", self.BASE)
                        if not job_url or job_url in seen_urls:
                            continue
                        seen_urls.add(job_url)

                        company_el = card.find(class_=re.compile(r"company|entreprise|employer|name", re.I))
                        company    = _clean(company_el.get_text()) if company_el else "N/A"
                        loc_el     = card.find(class_=re.compile(r"location|ville|city|region", re.I))
                        location   = _clean(loc_el.get_text())     if loc_el     else "Tunisia"
                        date_el    = card.find(["time","span"], class_=re.compile(r"date|posted|publi", re.I))
                        posted     = _clean(date_el.get_text())    if date_el    else ""
                        sector_el  = card.find(class_=re.compile(r"sector|secteur|domain|cat", re.I))
                        sector     = _clean(sector_el.get_text())  if sector_el  else ""

                        hr_contact = description = ""
                        try:
                            page.goto(job_url, timeout=20_000)
                            page.wait_for_load_state("domcontentloaded", timeout=10_000)
                            ds   = BeautifulSoup(page.content(), "lxml")
                            dt   = ds.get_text(" ", strip=True)
                            hr_contact  = _extract_hr(ds, dt)
                            body        = ds.find(class_=re.compile(r"description|body|content|detail", re.I))
                            description = _clean(body.get_text())[:300] if body else ""
                        except Exception:
                            pass

                        results.append(_make_entry(
                            source="Tanitjobs", company=company, job_title=title,
                            location=location, job_url=job_url, posted_date=posted,
                            description=description, sector=sector, hr_contact=hr_contact,
                        ))
                        added += 1

                    if added == 0:
                        break
                    pg += 1

            browser.close()

        print(f"   ➜ {len(results)} results from Tanitjobs")
        return results


# ══════════════════════════════════════════════════════════════
#  Emploi.nat.tn  (requests, SSL verify=False)
# ══════════════════════════════════════════════════════════════

class EmploiNatScraper(_HttpClient):
    BASE   = "https://www.emploi.nat.tn"
    SEARCH = BASE + "/offre-emploi"

    def __init__(self):
        super().__init__(verify_ssl=False)
        self.session.mount("https://", requests.adapters.HTTPAdapter(max_retries=1))

    def search(self, queries: List[str], max_results: int = 100) -> List[Dict]:
        results:   List[Dict] = []
        seen_urls: set        = set()

        for kw in queries:
            if len(results) >= max_results:
                break
            page = 1
            while len(results) < max_results:
                url  = f"{self.SEARCH}?motCle={quote(kw)}&page={page}"
                print(f"   [Emploi.nat] p{page} '{kw[:40]}'")
                soup = self.get(url, retries=2, delay=3.0, extra_headers={"Referer": self.BASE + "/"})
                if not soup:
                    break

                cards = soup.find_all(class_=re.compile(r"offre|annonce|result|job", re.I))
                if not cards:
                    break

                added = 0
                for card in cards:
                    if len(results) >= max_results:
                        break
                    title_el = card.find(["h2","h3","a"])
                    title    = _clean(title_el.get_text()) if title_el else ""
                    if not title or len(title) < 4:
                        continue

                    link_el = card.find("a", href=True)
                    job_url = _safe_url(link_el["href"] if link_el else "", self.BASE)
                    if not job_url or job_url in seen_urls:
                        continue
                    seen_urls.add(job_url)

                    company_el = card.find(class_=re.compile(r"company|entreprise|employer|societe", re.I))
                    company    = _clean(company_el.get_text()) if company_el else "N/A"
                    loc_el     = card.find(class_=re.compile(r"location|ville|region|gouvernorat", re.I))
                    location   = _clean(loc_el.get_text())     if loc_el     else "Tunisia"
                    date_el    = card.find(["time","span"], class_=re.compile(r"date|posted|publi", re.I))
                    posted     = _clean(date_el.get_text())    if date_el    else ""

                    hr_contact = description = ""
                    ds, dt = self.get_detail(job_url)
                    if ds:
                        hr_contact  = _extract_hr(ds, dt)
                        body        = ds.find(class_=re.compile(r"description|body|content", re.I))
                        description = _clean(body.get_text())[:300] if body else ""

                    results.append(_make_entry(
                        source="Emploi.nat.tn", company=company, job_title=title,
                        location=location, job_url=job_url, posted_date=posted,
                        description=description, hr_contact=hr_contact,
                    ))
                    added += 1

                if added == 0:
                    break
                page += 1

        print(f"   ➜ {len(results)} results from Emploi.nat.tn")
        return results


# ══════════════════════════════════════════════════════════════
#  OptionCarriere  (requests, corrected URL)
# ══════════════════════════════════════════════════════════════

class OptionCarriereScraper(_HttpClient):
    BASE   = "https://www.optioncarriere.tn"
    SEARCH = BASE + "/emploi/"

    def search(self, queries: List[str], max_results: int = 100) -> List[Dict]:
        results:   List[Dict] = []
        seen_urls: set        = set()

        for kw in queries:
            if len(results) >= max_results:
                break
            page = 1
            while len(results) < max_results:
                url  = f"{self.SEARCH}?s={quote(kw)}&l=Tunisie&p={page}"
                print(f"   [OptionCarriere] p{page} '{kw[:40]}'")
                soup = self.get(url, extra_headers={"Referer": self.BASE + "/"})
                if not soup:
                    break

                cards = (
                    soup.find_all("article", class_=re.compile(r"job|offer|card", re.I))
                    or soup.select("div.job, div.offer, li.job")
                    or soup.find_all("div", class_=re.compile(r"job|offer|result|card", re.I))[:30]
                )
                if not cards:
                    break

                added = 0
                for card in cards:
                    if len(results) >= max_results:
                        break
                    title_el = (card.find(["h2","h3","h4"], class_=re.compile(r"title|poste|job", re.I))
                                or card.find(["h2","h3","h4"]) or card.find("a"))
                    title = _clean(title_el.get_text()) if title_el else ""
                    if not title or len(title) < 4:
                        continue

                    link_el = card.find("a", href=True)
                    job_url = _safe_url(link_el["href"] if link_el else "", self.BASE)
                    if not job_url or job_url in seen_urls:
                        continue
                    seen_urls.add(job_url)

                    company_el = card.find(class_=re.compile(r"company|entreprise|employer", re.I))
                    company    = _clean(company_el.get_text()) if company_el else "N/A"
                    loc_el     = card.find(class_=re.compile(r"location|ville|city", re.I))
                    location   = _clean(loc_el.get_text())    if loc_el     else "Tunisia"
                    date_el    = card.find(["time","span"], class_=re.compile(r"date|posted|publi", re.I))
                    posted     = _clean(date_el.get_text())   if date_el    else ""
                    sector_el  = card.find(class_=re.compile(r"sector|secteur|domain|categorie", re.I))
                    sector     = _clean(sector_el.get_text()) if sector_el  else ""

                    hr_contact = description = ""
                    ds, dt = self.get_detail(job_url)
                    if ds:
                        hr_contact  = _extract_hr(ds, dt)
                        body        = ds.find(class_=re.compile(r"description|body|content", re.I))
                        description = _clean(body.get_text())[:300] if body else ""

                    results.append(_make_entry(
                        source="OptionCarriere", company=company, job_title=title,
                        location=location, job_url=job_url, posted_date=posted,
                        description=description, sector=sector, hr_contact=hr_contact,
                    ))
                    added += 1

                if added == 0:
                    break
                page += 1

        print(f"   ➜ {len(results)} results from OptionCarriere")
        return results


# ══════════════════════════════════════════════════════════════
#  Indeed  (Playwright — bypasses 403)
# ══════════════════════════════════════════════════════════════

class IndeedScraper:
    BASE   = "https://www.indeed.com"
    SEARCH = BASE + "/jobs"

    def search(self, queries: List[str], max_results: int = 100) -> List[Dict]:
        try:
            from playwright.sync_api import sync_playwright
        except ImportError:
            print("   ⚠️  Playwright not installed. Skipping Indeed.")
            return []

        results:   List[Dict] = []
        seen_urls: set        = set()

        with sync_playwright() as pw:
            browser = pw.chromium.launch(headless=True, slow_mo=40)
            ctx     = browser.new_context(user_agent=random.choice(USER_AGENTS))
            page    = ctx.new_page()

            for kw in queries:
                if len(results) >= max_results:
                    break
                start = 0
                while len(results) < max_results:
                    url = f"{self.SEARCH}?q={quote(kw)}&l=Tunisia&start={start}"
                    print(f"   [Indeed] start={start} '{kw[:40]}'")
                    try:
                        page.goto(url, timeout=30_000)
                        page.wait_for_load_state("domcontentloaded", timeout=15_000)
                        time.sleep(1.5)
                        html = page.content()
                    except Exception as e:
                        print(f"   ⚠️  {e}"); break

                    soup  = BeautifulSoup(html, "lxml")
                    cards = (
                        soup.find_all("div", class_=re.compile(r"job_seen_beacon|jobCard|tapItem", re.I))
                        or soup.find_all("li",  class_=re.compile(r"result|job", re.I))
                        or soup.find_all("div", attrs={"data-jk": True})
                    )
                    if not cards:
                        break

                    added = 0
                    for card in cards:
                        if len(results) >= max_results:
                            break
                        title_el = (card.find(["h2","h3"], class_=re.compile(r"title|jobTitle", re.I))
                                    or card.find("h2"))
                        title = _clean(title_el.get_text()) if title_el else ""
                        if not title or len(title) < 4:
                            continue

                        link_el = card.find("a", href=True)
                        job_url = _safe_url(link_el["href"] if link_el else "", self.BASE)
                        if not job_url or job_url in seen_urls:
                            continue
                        seen_urls.add(job_url)

                        company_el = card.find(class_=re.compile(r"company|companyName|employer", re.I))
                        company    = _clean(company_el.get_text()) if company_el else "N/A"
                        loc_el     = card.find(class_=re.compile(r"location|companyLocation", re.I))
                        location   = _clean(loc_el.get_text())     if loc_el     else "Tunisia"

                        hr_contact = description = ""
                        try:
                            page.goto(job_url, timeout=20_000)
                            page.wait_for_load_state("domcontentloaded", timeout=10_000)
                            ds   = BeautifulSoup(page.content(), "lxml")
                            dt   = ds.get_text(" ", strip=True)
                            hr_contact  = _extract_hr(ds, dt)
                            body        = ds.find(id=re.compile(r"jobDescriptionText|job-description", re.I))
                            description = _clean(body.get_text())[:300] if body else ""
                        except Exception:
                            pass

                        results.append(_make_entry(
                            source="Indeed", company=company, job_title=title,
                            location=location, job_url=job_url,
                            description=description, hr_contact=hr_contact,
                        ))
                        added += 1

                    if added == 0:
                        break
                    start += 10

            browser.close()

        print(f"   ➜ {len(results)} results from Indeed")
        return results


# ══════════════════════════════════════════════════════════════
#  LinkedIn  (Playwright — unchanged, was working)
# ══════════════════════════════════════════════════════════════

class LinkedInScraper:
    BASE_JOBS = "https://www.linkedin.com/jobs/search/"
    LOGIN_URL = "https://www.linkedin.com/login"

    def __init__(self):
        self._pw_ctx = self._browser = self._page = None

    def _start(self) -> bool:
        try:
            from playwright.sync_api import sync_playwright
            self._pw_ctx  = sync_playwright().__enter__()
            self._browser = self._pw_ctx.chromium.launch(headless=True, slow_mo=50)
            ctx           = self._browser.new_context(user_agent=random.choice(USER_AGENTS))
            self._page    = ctx.new_page()
            return True
        except Exception as exc:
            print(f"   ⚠️  Playwright unavailable: {exc}. Skipping LinkedIn.")
            return False

    def _stop(self):
        try:
            if self._browser: self._browser.close()
            if self._pw_ctx:  self._pw_ctx.__exit__(None, None, None)
        except Exception:
            pass

    def _login(self, email, password):
        try:
            self._page.goto(self.LOGIN_URL, timeout=30_000)
            self._page.fill("#username", email)
            self._page.fill("#password", password)
            self._page.click("button[type=submit]")
            self._page.wait_for_load_state("networkidle", timeout=20_000)
            if "feed" in self._page.url:
                print("   ✅ LinkedIn login successful.")
        except Exception as e:
            print(f"   ⚠️  Login error: {e}")

    def _build_url(self, kw, city, size_code, start=0):
        p = [f"keywords={quote(kw)}", f"location={quote(city)}", "f_JT=I", f"start={start}"]
        if size_code:
            p.append(f"f_CS={size_code}")
        return self.BASE_JOBS + "?" + "&".join(p)

    def _parse(self, html: str) -> List[Dict]:
        soup  = BeautifulSoup(html, "lxml")
        cards = (
            soup.find_all("div",  class_=re.compile(r"base-card|job-search-card", re.I))
            or soup.find_all("li", class_=re.compile(r"jobs-search-results__list-item", re.I))
        )
        out = []
        for card in cards:
            title_el   = card.find(["h3","h2"], class_=re.compile(r"title", re.I)) or card.find("a")
            company_el = card.find(["h4","a"],  class_=re.compile(r"subtitle|company", re.I))
            loc_el     = card.find("span",      class_=re.compile(r"location", re.I))
            link_el    = (card.find("a", class_=re.compile(r"base-card__full-link|job-card", re.I))
                          or card.find("a", href=True))
            date_el    = card.find("time")
            title   = _clean(title_el.get_text())   if title_el   else ""
            company = _clean(company_el.get_text()) if company_el else ""
            if not title:
                continue
            job_url     = _safe_url(link_el["href"] if link_el else "", "https://www.linkedin.com")
            company_url = ""
            if company_el and company_el.name == "a":
                company_url = _safe_url(company_el.get("href",""), "https://www.linkedin.com")
            rec_el     = card.find(class_=re.compile(r"recruiter|hiring", re.I))
            hr_contact = _clean(rec_el.get_text()) if rec_el else ""
            out.append(_make_entry(
                source="LinkedIn", company=company, job_title=title,
                location=_clean(loc_el.get_text()) if loc_el else "",
                job_url=job_url, company_url=company_url,
                posted_date=date_el.get("datetime","") if date_el else "",
                hr_contact=hr_contact,
            ))
        return out

    def search(self, queries: List[str], company_size="any",
               max_results=150, email="", password="") -> List[Dict]:
        if not self._start():
            return []
        results: List[Dict] = []
        seen_urls: set      = set()
        try:
            if email and password:
                self._login(email, password)
            size_code = COMPANY_SIZE_CODES.get(company_size.lower())

            # Use first 8 queries × first 3 cities for LinkedIn
            for kw in queries[:8]:
                if len(results) >= max_results:
                    break
                for city in TN_CITIES[:3]:
                    if len(results) >= max_results:
                        break
                    pg = 0
                    while len(results) < max_results and pg < 8:
                        url = self._build_url(kw, city, size_code, pg * 25)
                        print(f"   [LinkedIn] city={city} p{pg+1} kw='{kw[:30]}'")
                        try:
                            self._page.goto(url, timeout=30_000)
                            self._page.wait_for_load_state("domcontentloaded", timeout=15_000)
                            time.sleep(1.8)
                            self._page.evaluate("window.scrollTo(0,document.body.scrollHeight)")
                            time.sleep(1.2)
                            jobs = self._parse(self._page.content())
                        except Exception as e:
                            print(f"   ⚠️  {e}"); break
                        if not jobs:
                            break
                        new = [j for j in jobs if j["job_url"] not in seen_urls]
                        for j in new:
                            seen_urls.add(j["job_url"])
                        results.extend(new)
                        pg += 1
                        time.sleep(1.5)
        finally:
            self._stop()
        print(f"   ➜ {len(results)} results from LinkedIn")
        return results


# ══════════════════════════════════════════════════════════════
#  Master scraper
# ══════════════════════════════════════════════════════════════

class TunisiaInternshipScraper:

    def scrape(
        self,
        keywords: str = "informatique",
        extra_domains: Optional[List[str]] = None,
        company_size: str = "any",
        max_results: int = 300,
        use_linkedin: bool = True,
        use_indeed: bool = True,
        use_optioncarriere: bool = True,
        use_emploinat: bool = True,
        linkedin_email: str = "",
        linkedin_password: str = "",
    ) -> List[Dict]:

        queries = _build_queries(keywords, extra_domains or [])
        print(f"\n   🔑 Total search queries built: {len(queries)}")
        print(f"   First 10: {queries[:10]}")

        all_results: List[Dict] = []

        sources = [
            ("Keejob.com",        lambda: KeejobScraper().search(queries, max_results // 3)),
            ("Tanitjobs.com",     lambda: TanitjobsScraper().search(queries, max_results // 3)),
            ("Emploi.nat.tn",     lambda: EmploiNatScraper().search(queries, max_results // 4) if use_emploinat else []),
            ("OptionCarriere.tn", lambda: OptionCarriereScraper().search(queries, max_results // 4) if use_optioncarriere else []),
            ("Indeed.com",        lambda: IndeedScraper().search(queries, max_results // 3) if use_indeed else []),
        ]

        for name, fn in sources:
            _banner(name)
            try:
                r = fn()
                all_results.extend(r)
            except Exception as e:
                print(f"   ❌ {name} error: {e}")

        if use_linkedin:
            _banner("LinkedIn (Playwright)")
            try:
                r = LinkedInScraper().search(
                    queries=queries, company_size=company_size,
                    max_results=max_results // 2,
                    email=linkedin_email, password=linkedin_password,
                )
                all_results.extend(r)
            except Exception as e:
                print(f"   ❌ LinkedIn error: {e}")

        # Deduplicate
        seen: set = set()
        unique: List[Dict] = []
        for r in all_results:
            key = f"{_normalize_company(r['company'])}|{r['job_title'].lower()[:40]}"
            if key not in seen:
                seen.add(key)
                unique.append(r)

        # Sort: summer → internship → check
        unique.sort(key=lambda x: 0 if "Summer" in x.get("internship_type","")
                    else 1 if "Internship" in x.get("internship_type","") else 2)

        print(f"\n✅ Total unique results: {len(unique)}")
        return unique

    # ──────────────────────────────────────────────────────────
    #  Excel export
    # ──────────────────────────────────────────────────────────

    def export_to_excel(self, data: List[Dict], output_path: str = "internships.xlsx"):
        if not data:
            print("⚠️  No data to export.")
            return

        wb = Workbook()
        HDR_BG = "1F4E79"; HDR_FG = "FFFFFF"
        SUMMER_BG = "C6EFCE"; INTERN_BG = "E2EFDA"; ALT_BG = "EEF4FB"
        SOURCE_COLORS = {
            "Keejob":          "FFF2CC",
            "Tanitjobs":       "FCE4D6",
            "LinkedIn":        "DDEEFF",
            "Indeed":          "F0E6FF",
            "OptionCarriere":  "E6F9F1",
            "Emploi.nat.tn":   "FFF0E0",
        }
        thin = Side(border_style="thin", color="BDD7EE")
        brd  = Border(left=thin, right=thin, top=thin, bottom=thin)

        ws = wb.active
        ws.title = "Results"

        columns = [
            ("Source",22),("Company",28),("Sector",20),("Domain",18),
            ("Company Type",16),("Company Scale",20),("Location",20),
            ("Job / Internship Title",36),("Type",16),("Apply Link",44),
            ("Company Page",38),("HR Contact",52),("Posted",16),
            ("Description",54),("Applied? ✓",14),("Notes",30),("Scraped At",18),
        ]
        FIELD_MAP = [
            "source","company","sector","domain","company_type","company_size",
            "location","job_title","internship_type","internship_url",
            "company_url","hr_contact","posted_date","description",
            "applied","notes","scraped_at",
        ]

        for ci, (col_name, col_w) in enumerate(columns, 1):
            c = ws.cell(row=1, column=ci, value=col_name)
            c.font      = Font(bold=True, color=HDR_FG, name="Arial", size=11)
            c.fill      = PatternFill("solid", fgColor=HDR_BG)
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border    = brd
            ws.column_dimensions[get_column_letter(ci)].width = col_w

        ws.row_dimensions[1].height = 30
        ws.freeze_panes = "A2"

        for ri, entry in enumerate(data, 2):
            itype  = entry.get("internship_type","")
            source = entry.get("source","")
            bg = (SUMMER_BG if "Summer" in itype
                  else INTERN_BG if "Internship" in itype
                  else SOURCE_COLORS.get(source, ALT_BG if ri % 2 == 0 else "FFFFFF"))
            fill = PatternFill("solid", fgColor=bg)

            for ci, field in enumerate(FIELD_MAP, 1):
                val = entry.get(field, "")
                c   = ws.cell(row=ri, column=ci, value=val)
                c.font      = Font(name="Arial", size=10)
                c.fill      = fill
                c.border    = brd
                c.alignment = Alignment(vertical="center", wrap_text=(ci in [10,11,12,14]))
                if ci in (10, 11) and val and val.startswith("http"):
                    c.hyperlink = val
                    c.font = Font(name="Arial", size=10, color="0563C1", underline="single")

            ws.row_dimensions[ri].height = 22

        ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{len(data)+1}"

        # ── Summary sheet ──────────────────────────────────────
        ws2 = wb.create_sheet("Summary")
        ws2["A1"] = "Tunisia CS/IT Summer Internship Scrape — Summary"
        ws2["A1"].font = Font(bold=True, size=14, name="Arial", color=HDR_BG)
        ws2.merge_cells("A1:C1")

        by_source: Dict[str,int] = {}
        for d in data:
            s = d.get("source","?"); by_source[s] = by_source.get(s, 0) + 1

        stats = [
            ("Scraped on",             datetime.now().strftime("%Y-%m-%d %H:%M")),
            ("Total listings",         len(data)),
            ("✅ Summer internships",  sum(1 for d in data if "Summer"     in d.get("internship_type",""))),
            ("✅ General internships", sum(1 for d in data if "Internship" in d.get("internship_type",""))),
            ("Unique companies",       len({_normalize_company(d["company"]) for d in data if d.get("company")})),
            ("With HR contact info",   sum(1 for d in data if d.get("hr_contact"))),
            ("With apply link",        sum(1 for d in data if d.get("internship_url") or d.get("job_url"))),
            ("", ""),
            *[(f"— From {s}", c) for s, c in sorted(by_source.items(), key=lambda x: -x[1])],
        ]
        for i, (label, val) in enumerate(stats, 3):
            ws2.cell(row=i, column=1, value=label).font = Font(bold=True, name="Arial", size=11)
            ws2.cell(row=i, column=2, value=val).font   = Font(name="Arial", size=11)
        ws2.column_dimensions["A"].width = 34
        ws2.column_dimensions["B"].width = 22

        # ── How to Use sheet ───────────────────────────────────
        ws3 = wb.create_sheet("How to Use")
        ws3["A1"] = "How to use this sheet"
        ws3["A1"].font = Font(bold=True, size=13, name="Arial", color=HDR_BG)
        ws3.column_dimensions["A"].width = 24
        ws3.column_dimensions["B"].width = 70
        guide = [
            ("Applied? ✓",          "Type YES / NO / PENDING to track your applications."),
            ("Notes",               "Add interview dates, contact info, or personal notes."),
            ("HR Contact",          "📧 email  |  📞 phone  |  👤 HR person — all extracted from the job page."),
            ("Color: bright green", "Confirmed SUMMER internship (stage d'été / summer internship)."),
            ("Color: light green",  "Confirmed internship (stage / PFE / trainee / etc.)."),
            ("Color: yellow",       "Keejob.com"),
            ("Color: orange",       "Tanitjobs.com"),
            ("Color: blue",         "LinkedIn"),
            ("Color: purple",       "Indeed"),
            ("Color: teal",         "OptionCarriere.tn"),
            ("Color: peach",        "Emploi.nat.tn"),
            ("Apply Link",          "Click to open the job application page."),
            ("Filters",             "Use the row-1 dropdown arrows to filter by source, city, sector, type…"),
            ("Tip",                 "Sort the 'Type' column to see Summer internships at the top."),
            ("Domains searched",    ", ".join(CS_DOMAIN_KEYWORDS[:20]) + " … and more"),
        ]
        for i, (key, tip) in enumerate(guide, 3):
            ws3.cell(row=i, column=1, value=key).font = Font(bold=True, name="Arial")
            ws3.cell(row=i, column=2, value=tip).font = Font(name="Arial")

        wb.save(output_path)
        print(f"\n📊 Excel saved → {output_path}")

    # ── One-liner ──────────────────────────────────────────────

    def scrape_and_export(
        self,
        keywords: str = "informatique",
        extra_domains: Optional[List[str]] = None,
        company_size: str = "any",
        max_results: int = 300,
        use_linkedin: bool = True,
        use_indeed: bool = True,
        use_optioncarriere: bool = True,
        use_emploinat: bool = True,
        linkedin_email: str = "",
        linkedin_password: str = "",
        output_path: str = "tunisia_cs_internships.xlsx",
    ) -> List[Dict]:

        print(f"\n🚀 Tunisia CS/IT Internship Scraper  v2.2")
        print(f"   Base keyword   : {keywords}")
        print(f"   CS domains     : {len(CS_DOMAIN_KEYWORDS)} auto-domains "
              f"(AI, ML, data, web, mobile, cyber, cloud, DevOps, embedded …)")
        print(f"   Extra domains  : {extra_domains or 'none'}")
        print(f"   Size filter    : {company_size}")
        print(f"   Sources        : Keejob | Tanitjobs(PW) | Emploi.nat | OptionCarriere | "
              f"Indeed(PW)" + (" | LinkedIn(PW)" if use_linkedin else ""))
        print(f"   Max results    : {max_results}")

        data = self.scrape(
            keywords=keywords, extra_domains=extra_domains,
            company_size=company_size, max_results=max_results,
            use_linkedin=use_linkedin, use_indeed=use_indeed,
            use_optioncarriere=use_optioncarriere, use_emploinat=use_emploinat,
            linkedin_email=linkedin_email, linkedin_password=linkedin_password,
        )
        self.export_to_excel(data, output_path)
        return data


# ══════════════════════════════════════════════════════════════
#  RUN
# ══════════════════════════════════════════════════════════════

if __name__ == "__main__":
    scraper = TunisiaInternshipScraper()

    scraper.scrape_and_export(
        # Base keyword — scraper will auto-add ALL CS domains on top of this
        keywords           = "stage informatique",

        # Optional extra domains not already in CS_DOMAIN_KEYWORDS
        extra_domains      = ["blockchain", "ERP", "SAP", "simulation"],

        company_size       = "any",
        max_results        = 300,        # raise for more results (takes longer)
        use_linkedin       = True,
        use_indeed         = True,       # now uses Playwright — no more 403
        use_optioncarriere = True,
        use_emploinat      = True,

        # Uncomment for more LinkedIn results:
        # linkedin_email    = "you@email.com",
        # linkedin_password = "yourpassword",

        output_path        = "tunisia_cs_internships.xlsx",
    )