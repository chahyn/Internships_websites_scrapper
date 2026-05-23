"""
Tunisia LinkedIn IT/AI Company Scraper  —  v2.0
=================================================
Goal: Find ALL IT / AI / Tech companies and startups in Tunisia on LinkedIn
      (even if they have no internship posted) and extract everything useful
      for landing an internship:
        • Company name, industry, size, location
        • Company LinkedIn URL + website
        • HR / recruiter contacts (name, title, LinkedIn profile, email)
        • All current job posts + internship posts specifically
        • Any email addresses found on the company page
        • "Internship likelihood" score based on signals

Output: Excel with 4 sheets:
        - IT Companies      (all companies, sorted by internship score)
        - HR Contacts       (recruiters with LinkedIn + email)
        - Internship Posts  (active internship job listings)
        - Summary           (stats + how-to guide)

Install:
    pip install playwright requests beautifulsoup4 openpyxl lxml
    python -m playwright install chromium

How to run:
    # Basic (public data only — fewer results):
    python Entreprises_scraper.py

    # With LinkedIn login (recommended — unlocks HR emails + more companies):
    python Entreprises_scraper.py --email you@email.com --password yourpass

    # Watch the browser (useful for completing captchas or debugging):
    python Entreprises_scraper.py --no-headless --email you@email.com --password yourpass

    # Faster run — skip company enrichment and HR search:
    python Entreprises_scraper.py --no-enrich --no-hr

    # Limit number of companies collected:
    python Entreprises_scraper.py --max-companies 100

    # Custom output filename:
    python Entreprises_scraper.py --output my_results.xlsx

    # Full example with all options:
    python Entreprises_scraper.py \
        --email you@email.com \
        --password yourpass \
        --no-headless \
        --max-companies 300 \
        --output tn_it_companies_internships.xlsx

    NOTE: LinkedIn may prompt for a verification code on first login.
          Run with --no-headless to complete it manually in the browser window.
"""

from __future__ import annotations

import argparse
import random
import re
import time
import unicodedata
from datetime import datetime
from typing import Dict, List, Optional, Tuple
from urllib.parse import quote

from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ══════════════════════════════════════════════════════════════
#  CONFIGURATION — all searches in French
# ══════════════════════════════════════════════════════════════

COMPANY_SEARCH_QUERIES = [
    # IT / Tech générique
    "entreprise informatique Tunisie",
    "société informatique Tunis",
    "agence digitale Tunisie",
    "développement logiciel Tunisie",
    "société technologique Tunisie",
    "entreprise numérique Tunisie",
    "solutions informatiques Tunisie",
    "conseil informatique Tunisie",
    # IA / Data
    "intelligence artificielle Tunisie",
    "machine learning Tunisie",
    "data science Tunisie",
    "startup IA Tunisie",
    "ingénierie des données Tunisie",
    "analyse de données Tunisie",
    "big data Tunisie",
    # Web / Mobile
    "développement web Tunisie",
    "développement mobile Tunisie",
    "agence web Tunis",
    "fullstack Tunisie",
    "développeur React Tunisie",
    "développeur Angular Tunisie",
    # Cloud / DevOps / Sécurité
    "cloud computing Tunisie",
    "DevOps Tunisie",
    "cybersécurité Tunisie",
    "sécurité informatique Tunisie",
    "infrastructure IT Tunisie",
    # Offshore / ESN / SSII
    "ESN Tunisie",
    "SSII Tunisie",
    "société offshore informatique Tunisie",
    "nearshore Tunisie",
    "externalisation informatique Tunisie",
    "centre de services Tunisie",
    # Systèmes embarqués / IoT / Télécom
    "systèmes embarqués Tunisie",
    "IoT Tunisie",
    "télécommunications Tunisie",
    "réseaux informatiques Tunisie",
    "électronique embarquée Tunisie",
    # Fintech / Healthtech / Edtech
    "fintech Tunisie",
    "healthtech Tunisie",
    "edtech Tunisie",
    "insurtech Tunisie",
    # Startups
    "startup technologique Tunis",
    "startup informatique Sfax",
    "startup numérique Tunisie",
    "startup Sousse tech",
    "jeune entreprise tech Tunisie",
]

HR_TITLES = [
    "recruteur informatique Tunisie",
    "chargé de recrutement IT Tunisie",
    "responsable RH informatique Tunisie",
    "talent acquisition Tunisie",
    "directeur ressources humaines tech Tunisie",
    "DRH informatique Tunisie",
    "recruteur tech Tunis",
    "chargé RH développement logiciel Tunisie",
]

USER_AGENTS = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.3 Safari/605.1.15",
    "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/123.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:124.0) Gecko/20100101 Firefox/124.0",
]

EMAIL_RE = re.compile(r"[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}")
PHONE_RE = re.compile(r"(?:\+216|00216)?[\s\-]?\b[2-9]\d{7}\b")

# ══════════════════════════════════════════════════════════════
#  Helpers
# ══════════════════════════════════════════════════════════════

def _clean(text: Optional[str]) -> str:
    if not text:
        return ""
    return re.sub(r"\s+", " ", str(text)).strip()


def _normalize(name: str) -> str:
    name = name.lower().strip()
    for s in [" sarl"," sa"," llc"," sas"," spa"," snc"," inc"," ltd",
              " s.a"," s.a.r.l"," group"," groupe"," tunisie"," tunisia"]:
        name = name.replace(s, "")
    return unicodedata.normalize("NFKD", name).encode("ascii","ignore").decode().strip()


def _score_internship_likelihood(company: Dict) -> int:
    """Return 0-100 score based on internship signals."""
    score = 0
    if company.get("has_internship_posts"):                          score += 40
    if company.get("hr_contacts"):                                   score += 20
    if company.get("company_email"):                                 score += 10
    if company.get("is_hiring"):                                     score += 15
    size = company.get("company_size", "").lower()
    if any(x in size for x in ["11-50","51-200","201-500"]):         score += 15
    elif any(x in size for x in ["501-1000","1001-5000"]):           score += 10
    return min(score, 100)


def _extract_emails(text: str) -> List[str]:
    found = EMAIL_RE.findall(text)
    return [e for e in dict.fromkeys(found)
            if not any(x in e.lower() for x in
                       ["noreply","example","test@","webmaster","@sentry","@github"])]


def _extract_phones(text: str) -> List[str]:
    return [re.sub(r"\s+","",p) for p in dict.fromkeys(PHONE_RE.findall(text))]


# ══════════════════════════════════════════════════════════════
#  LinkedIn Scraper (Playwright)
# ══════════════════════════════════════════════════════════════

class LinkedInTunisiaScraper:
    LINKEDIN     = "https://www.linkedin.com"
    LOGIN_URL    = LINKEDIN + "/login"
    COMPANY_SRCH = LINKEDIN + "/search/results/companies/"
    PEOPLE_SRCH  = LINKEDIN + "/search/results/people/"
    JOBS_SRCH    = LINKEDIN + "/jobs/search/"

    def __init__(self, headless: bool = True, slow_mo: int = 60):
        self.headless  = headless
        self.slow_mo   = slow_mo
        self._pw       = None
        self._browser  = None
        self._ctx      = None
        self._page     = None
        self.logged_in = False

    # ── Browser lifecycle ──────────────────────────────────────

    def start(self):
        from playwright.sync_api import sync_playwright
        self._pw      = sync_playwright().__enter__()
        self._browser = self._pw.chromium.launch(
            headless=self.headless,
            slow_mo=self.slow_mo,
            args=["--no-sandbox","--disable-blink-features=AutomationControlled"],
        )
        self._ctx = self._browser.new_context(
            user_agent=random.choice(USER_AGENTS),
            viewport={"width": 1280, "height": 800},
            locale="fr-TN",
        )
        # Stealth: mask webdriver flag
        self._ctx.add_init_script(
            "Object.defineProperty(navigator,'webdriver',{get:()=>undefined})"
        )
        self._page = self._ctx.new_page()
        print("✅ Browser started.")

    def stop(self):
        try:
            if self._browser: self._browser.close()
            if self._pw:      self._pw.__exit__(None, None, None)
        except Exception:
            pass

    def _goto(self, url: str, wait: str = "domcontentloaded", timeout: int = 30_000) -> bool:
        try:
            self._page.goto(url, timeout=timeout)
            self._page.wait_for_load_state(wait, timeout=timeout)
            time.sleep(random.uniform(1.5, 3.0))
            return True
        except Exception as e:
            print(f"   ⚠️  Navigation error: {e}")
            return False

    def _soup(self) -> BeautifulSoup:
        return BeautifulSoup(self._page.content(), "lxml")

    def _text(self) -> str:
        return self._page.inner_text("body") or ""

    # ── Login ──────────────────────────────────────────────────

    def login(self, email: str, password: str) -> bool:
        print(f"\n🔐 Connexion en tant que {email} …")
        if not self._goto(self.LOGIN_URL):
            return False
        try:
            self._page.fill("#username", email)
            time.sleep(0.5)
            self._page.fill("#password", password)
            time.sleep(0.5)
            self._page.click("button[type=submit]")
            self._page.wait_for_load_state("networkidle", timeout=25_000)
            if "feed" in self._page.url or "mynetwork" in self._page.url:
                print("✅ Connexion réussie !")
                self.logged_in = True
                return True
            if "checkpoint" in self._page.url:
                print("⚠️  LinkedIn demande une vérification. Complétez-la dans le navigateur, puis appuyez sur Entrée.")
                input("Appuyez sur Entrée une fois terminé…")
                self.logged_in = True
                return True
            print(f"⚠️  La connexion a peut-être échoué. URL actuelle : {self._page.url}")
            return False
        except Exception as e:
            print(f"❌ Erreur de connexion : {e}")
            return False

    # ── Company search ─────────────────────────────────────────

    def search_companies(self, query: str, max_pages: int = 10) -> List[Dict]:
        """Search LinkedIn companies and return basic company info."""
        results = []
        print(f"\n   🔎 Recherche entreprises : '{query}'")

        for pg in range(1, max_pages + 1):
            url = f"{self.COMPANY_SRCH}?keywords={quote(query)}&page={pg}"
            if not self._goto(url):
                break

            soup  = self._soup()
            cards = (
                soup.find_all("li", class_=re.compile(r"reusable-search__result-container", re.I))
                or soup.find_all("div", class_=re.compile(r"entity-result", re.I))
                or soup.find_all("li", class_=re.compile(r"search-result", re.I))
                or soup.select("li.reusable-search__result-container, div.entity-result__item")
            )

            if not cards:
                print(f"      p{pg}: Aucune carte trouvée.")
                break

            added = 0
            for card in cards:
                company = self._parse_company_card(card)
                if company:
                    results.append(company)
                    added += 1

            print(f"      p{pg}: +{added} entreprises")
            if added == 0:
                break

            next_btn = soup.find("button", attrs={"aria-label": re.compile(r"next|suivant", re.I)})
            if not next_btn:
                break

        return results

    def _parse_company_card(self, card) -> Optional[Dict]:
        """Parse a single company search result card."""
        name_el = (
            card.find("span", class_=re.compile(r"entity-result__title-text|actor-name", re.I))
            or card.find(["h3","h4","span"], class_=re.compile(r"name|title", re.I))
            or card.find("a")
        )
        name = _clean(name_el.get_text()) if name_el else ""
        if not name or len(name) < 2:
            return None

        link_el = card.find("a", href=re.compile(r"/company/", re.I))
        li_url  = ""
        if link_el:
            href   = link_el.get("href","")
            li_url = ("https://www.linkedin.com" + href.split("?")[0]
                      if href.startswith("/") else href.split("?")[0])

        industry_el = (
            card.find("div", class_=re.compile(r"entity-result__primary-subtitle|subline", re.I))
            or card.find("span", class_=re.compile(r"industry|sector|secteur", re.I))
        )
        industry = _clean(industry_el.get_text()) if industry_el else ""

        loc_el = (
            card.find("div", class_=re.compile(r"entity-result__secondary-subtitle|location", re.I))
            or card.find("span", class_=re.compile(r"location|ville|localisation", re.I))
        )
        location = _clean(loc_el.get_text()) if loc_el else ""

        followers_el = card.find("div", class_=re.compile(r"entity-result__insights|follower", re.I))
        followers    = _clean(followers_el.get_text()) if followers_el else ""

        return {
            "company_name":         name,
            "linkedin_url":         li_url,
            "industry":             industry,
            "location":             location,
            "followers":            followers,
            "website":              "",
            "company_size":         "",
            "description":          "",
            "specialties":          "",
            "company_email":        "",
            "company_phone":        "",
            "hr_contacts":          [],
            "internship_posts":     [],
            "all_job_posts":        [],
            "has_internship_posts": False,
            "is_hiring":            False,
            "internship_score":     0,
            "scraped_at":           datetime.now().strftime("%Y-%m-%d %H:%M"),
        }

    # ── Company profile deep-dive ──────────────────────────────

    def enrich_company(self, company: Dict) -> Dict:
        """Visit the company's LinkedIn page and extract all useful details."""
        url = company.get("linkedin_url","")
        if not url:
            return company

        print(f"      📋 Enrichissement : {company['company_name'][:45]}")

        # ── About page ──────────────────────────────────────
        about_url = url.rstrip("/") + "/about/"
        if self._goto(about_url, timeout=20_000):
            soup = self._soup()
            text = self._text()

            # Website
            website_el = soup.find("a", href=re.compile(r"^https?://(?!linkedin)", re.I))
            if not website_el:
                website_el = soup.find("dt", string=re.compile(r"website|site web", re.I))
                if website_el:
                    website_el = website_el.find_next_sibling("dd")
                    website_el = website_el.find("a") if website_el else None
            if website_el:
                company["website"] = _clean(website_el.get("href","") or website_el.get_text())

            # Company size
            size_el = soup.find("dt", string=re.compile(r"company size|taille|effectif", re.I))
            if size_el:
                dd = size_el.find_next_sibling("dd")
                company["company_size"] = _clean(dd.get_text()) if dd else ""
            if not company["company_size"]:
                m = re.search(r"(\d[\d,\s]*(?:–|-)\s*\d[\d,\s]*\s*employ)", text, re.I)
                if m: company["company_size"] = m.group(1)

            # Description
            desc_el = (
                soup.find("p", class_=re.compile(r"description|about", re.I))
                or soup.find("section", class_=re.compile(r"about", re.I))
            )
            company["description"] = _clean(desc_el.get_text())[:500] if desc_el else ""

            # Specialties
            spec_el = soup.find("dt", string=re.compile(r"specialt|spécialités", re.I))
            if spec_el:
                dd = spec_el.find_next_sibling("dd")
                company["specialties"] = _clean(dd.get_text()) if dd else ""

            # Emails + phones
            company["company_email"] = "; ".join(_extract_emails(text)[:3])
            company["company_phone"] = "; ".join(_extract_phones(text)[:2])

        # ── Jobs page — collect ALL posts + flag internship ones ─
        jobs_url = url.rstrip("/") + "/jobs/"
        if self._goto(jobs_url, timeout=20_000):
            soup = self._soup()

            internship_kw = ["stage","intern","pfe","pfa","stagiaire","trainee","apprenti"]
            job_links     = soup.find_all("a", href=re.compile(r"/jobs/view/", re.I))

            intern_posts  = []
            all_job_posts = []

            for link in job_links[:30]:
                title = _clean(link.get_text())
                if not title:
                    continue
                href = link.get("href","")
                full = ("https://www.linkedin.com" + href
                        if href.startswith("/") else href).split("?")[0]

                all_job_posts.append({"title": title, "url": full})
                if any(k in title.lower() for k in internship_kw):
                    intern_posts.append({"title": title, "url": full})

            company["all_job_posts"]        = all_job_posts
            company["internship_posts"]     = intern_posts
            company["has_internship_posts"] = len(intern_posts) > 0
            company["is_hiring"]            = bool(job_links)

        company["internship_score"] = _score_internship_likelihood(company)
        return company

    # ── HR / Recruiter people search ───────────────────────────

    def find_hr_contacts(self, company_name: str, company_linkedin_id: str = "") -> List[Dict]:
        """Search for HR / recruiters at a specific company."""
        contacts = []
        hr_kw    = ["recruteur","recruiter","rh","hr","talent acquisition",
                    "ressources humaines","human resources","drh","chargé de recrutement"]

        params = (
            f"keywords={quote(company_name + ' recruteur OR recruiter OR RH')}"
            f"&geoUrn=%5B%22105533334%22%5D"
        )
        if company_linkedin_id:
            params += f"&currentCompany=%5B%22{company_linkedin_id}%22%5D"

        url = f"{self.PEOPLE_SRCH}?{params}"
        if not self._goto(url, timeout=20_000):
            return contacts

        soup  = self._soup()
        cards = (
            soup.find_all("li", class_=re.compile(r"reusable-search__result-container", re.I))
            or soup.find_all("div", class_=re.compile(r"entity-result", re.I))
        )

        for card in cards[:10]:
            name_el  = (
                card.find("span", class_=re.compile(r"entity-result__title-text|actor-name", re.I))
                or card.find(["span","a"], class_=re.compile(r"name", re.I))
            )
            title_el = card.find("div", class_=re.compile(r"entity-result__primary-subtitle", re.I))
            loc_el   = card.find("div", class_=re.compile(r"entity-result__secondary-subtitle", re.I))
            link_el  = card.find("a", href=re.compile(r"/in/", re.I))

            name  = _clean(name_el.get_text())  if name_el  else ""
            title = _clean(title_el.get_text()) if title_el else ""
            loc   = _clean(loc_el.get_text())   if loc_el   else ""
            li_url = ""
            if link_el:
                href   = link_el.get("href","")
                li_url = ("https://www.linkedin.com" + href.split("?")[0]
                          if href.startswith("/") else href.split("?")[0])

            if not name:
                continue

            title_lower   = title.lower()
            is_hr         = any(k in title_lower for k in hr_kw)
            company_match = (company_name.lower()[:15] in title_lower
                             or company_name.lower()[:15] in _clean(card.get_text()).lower())

            if not (is_hr or company_match):
                continue

            email = ""
            if li_url and self.logged_in:
                email = self._get_contact_email(li_url)

            contacts.append({
                "name":         name,
                "title":        title,
                "location":     loc,
                "linkedin_url": li_url,
                "email":        email,
            })

        return contacts

    def _get_contact_email(self, profile_url: str) -> str:
        contact_url = profile_url.rstrip("/") + "/overlay/contact-info/"
        if not self._goto(contact_url, timeout=15_000):
            return ""
        emails = _extract_emails(self._text())
        return emails[0] if emails else ""

    # ── Jobs search for internships ────────────────────────────

    def search_internship_jobs(self, max_results: int = 200) -> List[Dict]:
        """Search LinkedIn jobs for internship postings in Tunisia."""
        jobs = []
        seen = set()
        kws  = [
            "stage informatique Tunisie",
            "stage PFE Tunisie",
            "stage développeur Tunisie",
            "stagiaire data science Tunisie",
            "stage intelligence artificielle Tunisie",
            "stage cybersécurité Tunisie",
            "stage cloud DevOps Tunisie",
            "stage d'été informatique Tunisie",
            "stage systèmes embarqués Tunisie",
            "stage réseaux informatiques Tunisie",
            "stage fullstack Tunisie",
            "stage mobile Tunisie",
        ]

        for kw in kws:
            if len(jobs) >= max_results:
                break
            url = f"{self.JOBS_SRCH}?keywords={quote(kw)}&location=Tunisie&f_JT=I"
            if not self._goto(url):
                continue

            for _ in range(3):
                self._page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
                time.sleep(1.5)

            soup  = self._soup()
            cards = (
                soup.find_all("div", class_=re.compile(r"base-card|job-search-card|job-card-container", re.I))
                or soup.find_all("li", class_=re.compile(r"jobs-search-results__list-item", re.I))
                or soup.find_all("div", attrs={"data-job-id": True})
            )

            for card in cards:
                title_el   = (card.find(["h3","h2"], class_=re.compile(r"title|jobTitle", re.I))
                              or card.find("h3"))
                company_el = card.find(["h4","a"], class_=re.compile(r"company|subtitle", re.I))
                loc_el     = card.find("span", class_=re.compile(r"location", re.I))
                link_el    = (card.find("a", href=re.compile(r"/jobs/view/", re.I))
                              or card.find("a", href=True))
                date_el    = card.find("time")

                title   = _clean(title_el.get_text())   if title_el   else ""
                company = _clean(company_el.get_text()) if company_el else ""
                loc     = _clean(loc_el.get_text())     if loc_el     else "Tunisie"
                href    = link_el.get("href","")        if link_el    else ""
                job_url = ("https://www.linkedin.com" + href.split("?")[0]
                           if href.startswith("/") else href.split("?")[0])

                if not title or job_url in seen:
                    continue
                seen.add(job_url)

                jobs.append({
                    "title":    title,
                    "company":  company,
                    "location": loc,
                    "url":      job_url,
                    "posted":   date_el.get("datetime","") if date_el else "",
                    "keyword":  kw,
                })

            print(f"   [Offres] '{kw[:45]}' → {len(jobs)} au total")

        return jobs[:max_results]

    # ── Full pipeline ──────────────────────────────────────────

    def run(
        self,
        email: str = "",
        password: str = "",
        enrich: bool = True,
        find_hr: bool = True,
        max_companies: int = 300,
        max_hr_per_company: int = 5,
    ) -> Tuple[List[Dict], List[Dict], List[Dict]]:
        """
        Run the full scrape.
        Returns: (companies, hr_contacts, internship_jobs)
        """
        self.start()

        try:
            if email and password:
                self.login(email, password)
            else:
                print("\n⚠️  Pas d'identifiants — scraping public uniquement (moins de résultats).")
                print("    Relancez avec --email et --password pour un accès complet.\n")

            # ── Phase 1 : Découverte des entreprises ──────────
            print("\n" + "═"*55)
            print("  PHASE 1 : Découverte des entreprises IT/AI en Tunisie")
            print("═"*55)

            all_companies: Dict[str, Dict] = {}

            for query in COMPANY_SEARCH_QUERIES:
                if len(all_companies) >= max_companies:
                    break
                try:
                    found = self.search_companies(query, max_pages=5)
                    for c in found:
                        key = _normalize(c["company_name"])
                        # ← No IT filter: keep ALL companies found via IT queries
                        if key and key not in all_companies:
                            all_companies[key] = c
                except Exception as e:
                    print(f"   ❌ Erreur recherche '{query}': {e}")

            companies = list(all_companies.values())
            print(f"\n✅ Phase 1 terminée : {len(companies)} entreprises uniques trouvées.")

            # ── Phase 2 : Enrichissement ──────────────────────
            if enrich:
                print("\n" + "═"*55)
                print("  PHASE 2 : Enrichissement des profils entreprises")
                print("═"*55)
                for i, c in enumerate(companies):
                    print(f"   [{i+1}/{len(companies)}] {c['company_name'][:50]}")
                    try:
                        companies[i] = self.enrich_company(c)
                    except Exception as e:
                        print(f"      ⚠️  Erreur enrichissement : {e}")
                    time.sleep(random.uniform(1.0, 2.5))

            # ── Phase 3 : Contacts RH ─────────────────────────
            all_hr: List[Dict] = []
            if find_hr:
                print("\n" + "═"*55)
                print("  PHASE 3 : Recherche des contacts RH / Recruteurs")
                print("═"*55)
                for i, c in enumerate(companies):
                    print(f"   [{i+1}/{len(companies)}] RH : {c['company_name'][:45]}")
                    try:
                        hr = self.find_hr_contacts(c["company_name"])[:max_hr_per_company]
                        companies[i]["hr_contacts"] = hr
                        for contact in hr:
                            all_hr.append({
                                **contact,
                                "company":          c["company_name"],
                                "company_linkedin": c.get("linkedin_url",""),
                            })
                    except Exception as e:
                        print(f"      ⚠️  Erreur RH : {e}")
                    time.sleep(random.uniform(1.5, 3.0))

            # ── Phase 4 : Offres de stage actives ────────────
            print("\n" + "═"*55)
            print("  PHASE 4 : Recherche des offres de stage actives")
            print("═"*55)
            try:
                intern_jobs = self.search_internship_jobs(max_results=300)
            except Exception as e:
                print(f"   ❌ Erreur recherche offres : {e}")
                intern_jobs = []

            print(f"\n✅ Phase 4 terminée : {len(intern_jobs)} offres de stage trouvées.")

            # Sort by internship score descending
            companies.sort(key=lambda x: x.get("internship_score", 0), reverse=True)

            return companies, all_hr, intern_jobs

        finally:
            self.stop()


# ══════════════════════════════════════════════════════════════
#  Excel Export
# ══════════════════════════════════════════════════════════════

def export_to_excel(
    companies: List[Dict],
    hr_contacts: List[Dict],
    intern_jobs: List[Dict],
    output_path: str = "tn_it_companies_internships.xlsx",
):
    wb = Workbook()

    HDR_BG  = "1F4E79"; HDR_FG = "FFFFFF"
    HIGH_BG = "C6EFCE"   # green  — score ≥ 60
    MED_BG  = "FFEB9C"   # yellow — score 30-59
    ALT_BG  = "EEF4FB"   # light blue — alternating rows
    thin    = Side(border_style="thin", color="BDD7EE")
    brd     = Border(left=thin, right=thin, top=thin, bottom=thin)

    def _hdr(ws, row, cols):
        for ci, (label, width) in enumerate(cols, 1):
            c = ws.cell(row=row, column=ci, value=label)
            c.font      = Font(bold=True, color=HDR_FG, name="Arial", size=11)
            c.fill      = PatternFill("solid", fgColor=HDR_BG)
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border    = brd
            ws.column_dimensions[get_column_letter(ci)].width = width
        ws.row_dimensions[row].height = 30
        ws.freeze_panes = f"A{row+1}"
        ws.auto_filter.ref = f"A{row}:{get_column_letter(len(cols))}{row}"

    def _cell(ws, ri, ci, val, bg, link=False, wrap=False):
        c = ws.cell(row=ri, column=ci, value=val)
        c.font      = Font(name="Arial", size=10,
                           color="0563C1" if link else "000000",
                           underline="single" if link else None)
        c.fill      = PatternFill("solid", fgColor=bg)
        c.border    = brd
        c.alignment = Alignment(vertical="center", wrap_text=wrap)
        if link and val and str(val).startswith("http"):
            c.hyperlink = val

    # ══════════════════════════════════════════════════════
    # Sheet 1 — IT Companies
    # ══════════════════════════════════════════════════════
    ws1 = wb.active
    ws1.title = "IT Companies"

    COMPANY_COLS = [
        ("Score\nStage",        12),
        ("Nom de l'entreprise", 32),
        ("Secteur / Industrie", 28),
        ("Localisation",        22),
        ("Taille",              18),
        ("LinkedIn URL",        44),
        ("Site Web",            32),
        ("Email entreprise",    32),
        ("Téléphone",           18),
        ("Contacts RH\n(nb)",   12),
        ("Offres stage\n(nb)",  12),
        ("Toutes offres\n(nb)", 12),
        ("En recrutement ?",    14),
        ("Description",         55),
        ("Spécialités",         40),
        ("Abonnés",             14),
        ("Scraped le",          18),
    ]

    _hdr(ws1, 1, COMPANY_COLS)

    for ri, c in enumerate(companies, 2):
        score = c.get("internship_score", 0)
        bg    = (HIGH_BG if score >= 60
                 else MED_BG if score >= 30
                 else ALT_BG if ri % 2 == 0
                 else "FFFFFF")

        row_data = [
            score,
            c.get("company_name",""),
            c.get("industry",""),
            c.get("location",""),
            c.get("company_size",""),
            c.get("linkedin_url",""),
            c.get("website",""),
            c.get("company_email",""),
            c.get("company_phone",""),
            len(c.get("hr_contacts",[])),
            len(c.get("internship_posts",[])),
            len(c.get("all_job_posts",[])),
            "✅ Oui" if c.get("is_hiring") else "—",
            c.get("description","")[:300],
            c.get("specialties","")[:200],
            c.get("followers",""),
            c.get("scraped_at",""),
        ]

        for ci, val in enumerate(row_data, 1):
            is_link = ci in (6, 7) and str(val).startswith("http")
            _cell(ws1, ri, ci, val, bg, link=is_link, wrap=(ci in (14, 15)))
        ws1.row_dimensions[ri].height = 22

    # ══════════════════════════════════════════════════════
    # Sheet 2 — HR Contacts
    # ══════════════════════════════════════════════════════
    ws2 = wb.create_sheet("HR Contacts")

    HR_COLS = [
        ("Entreprise",          30),
        ("Nom RH / Recruteur",  26),
        ("Titre / Poste",       32),
        ("Profil LinkedIn",     44),
        ("Email",               32),
        ("Localisation",        22),
        ("LinkedIn Entreprise", 44),
        ("Notes",               30),
    ]

    _hdr(ws2, 1, HR_COLS)

    for ri, h in enumerate(hr_contacts, 2):
        bg = ALT_BG if ri % 2 == 0 else "FFFFFF"
        row_data = [
            h.get("company",""),
            h.get("name",""),
            h.get("title",""),
            h.get("linkedin_url",""),
            h.get("email",""),
            h.get("location",""),
            h.get("company_linkedin",""),
            "",
        ]
        for ci, val in enumerate(row_data, 1):
            is_link = ci in (4, 7) and str(val).startswith("http")
            _cell(ws2, ri, ci, val, bg, link=is_link)
        ws2.row_dimensions[ri].height = 20

    # ══════════════════════════════════════════════════════
    # Sheet 3 — Internship Posts
    # ══════════════════════════════════════════════════════
    ws3 = wb.create_sheet("Offres de Stage")

    JOB_COLS = [
        ("Titre du poste",      38),
        ("Entreprise",          28),
        ("Localisation",        22),
        ("Lien LinkedIn",       48),
        ("Publié le",           18),
        ("Mot-clé recherche",   34),
        ("Postulé ? ✓",        14),
        ("Notes",               30),
    ]

    _hdr(ws3, 1, JOB_COLS)

    for ri, j in enumerate(intern_jobs, 2):
        bg = ALT_BG if ri % 2 == 0 else "FFFFFF"
        row_data = [
            j.get("title",""),
            j.get("company",""),
            j.get("location",""),
            j.get("url",""),
            j.get("posted",""),
            j.get("keyword",""),
            "",
            "",
        ]
        for ci, val in enumerate(row_data, 1):
            is_link = ci == 4 and str(val).startswith("http")
            _cell(ws3, ri, ci, val, bg, link=is_link)
        ws3.row_dimensions[ri].height = 20

    # ══════════════════════════════════════════════════════
    # Sheet 4 — Summary
    # ══════════════════════════════════════════════════════
    ws4 = wb.create_sheet("Résumé")
    ws4["A1"] = "🇹🇳 Entreprises IT/AI Tunisie — Chasseur de Stage LinkedIn"
    ws4["A1"].font = Font(bold=True, size=14, name="Arial", color=HDR_BG)
    ws4.merge_cells("A1:C1")
    ws4.column_dimensions["A"].width = 42
    ws4.column_dimensions["B"].width = 24

    stats = [
        ("Scraping effectué le",              datetime.now().strftime("%Y-%m-%d %H:%M")),
        ("Total entreprises IT/AI",            len(companies)),
        ("Score élevé (≥ 60) — priorité",     sum(1 for c in companies if c.get("internship_score",0) >= 60)),
        ("Score moyen (30-59)",                sum(1 for c in companies if 30 <= c.get("internship_score",0) < 60)),
        ("Score faible (< 30) — pas de post", sum(1 for c in companies if c.get("internship_score",0) < 30)),
        ("Entreprises avec contacts RH",       sum(1 for c in companies if c.get("hr_contacts"))),
        ("Total contacts RH trouvés",          len(hr_contacts)),
        ("Entreprises qui recrutent",          sum(1 for c in companies if c.get("is_hiring"))),
        ("Offres de stage actives",            len(intern_jobs)),
        ("Entreprises avec email",             sum(1 for c in companies if c.get("company_email"))),
        ("", ""),
        ("── COMMENT UTILISER ──", ""),
        ("Colonne A (Score Stage)",   "0–100 : plus c'est haut, plus le stage est probable"),
        ("Lignes vertes",             "Meilleures cibles : score ≥ 60"),
        ("Lignes jaunes",             "Bonnes cibles : score 30–59"),
        ("Lignes blanches/bleues",    "Entreprises sans post visible — à contacter directement"),
        ("Feuille HR Contacts",       "Recruteurs directs — LinkedIn + email si disponible"),
        ("Feuille Offres de Stage",   "Offres actives — postuler directement"),
        ("Colonne 'Toutes offres'",   "Nb d'offres publiées (même sans stage) — signe d'activité"),
        ("Postulé ? ✓",              "Taper OUI / NON / EN COURS pour suivre vos candidatures"),
    ]

    for i, (label, val) in enumerate(stats, 3):
        ws4.cell(row=i, column=1, value=label).font = Font(bold=True, name="Arial", size=11)
        ws4.cell(row=i, column=2, value=val).font   = Font(name="Arial", size=11)

    wb.save(output_path)
    print(f"\n📊 Excel enregistré → {output_path}")
    print(f"   • Feuille 'IT Companies'   : {len(companies)} entreprises (triées par score stage)")
    print(f"   • Feuille 'HR Contacts'    : {len(hr_contacts)} recruteurs")
    print(f"   • Feuille 'Offres de Stage': {len(intern_jobs)} offres actives")
    print(f"   • Feuille 'Résumé'         : statistiques + guide d'utilisation")


# ══════════════════════════════════════════════════════════════
#  CLI entry point
# ══════════════════════════════════════════════════════════════

def main():
    parser = argparse.ArgumentParser(
        description="Scrape LinkedIn pour trouver des entreprises IT/AI en Tunisie + contacts RH + offres de stage."
    )
    parser.add_argument("--email",         default="", help="Email LinkedIn")
    parser.add_argument("--password",      default="", help="Mot de passe LinkedIn")
    parser.add_argument("--no-headless",   action="store_true", help="Afficher le navigateur")
    parser.add_argument("--no-enrich",     action="store_true", help="Ignorer l'enrichissement des profils")
    parser.add_argument("--no-hr",         action="store_true", help="Ignorer la recherche RH")
    parser.add_argument("--max-companies", type=int, default=300, help="Nombre max d'entreprises")
    parser.add_argument("--output",        default="tn_it_companies_internships.xlsx")
    args = parser.parse_args()

    print("🚀 Tunisia LinkedIn IT/AI Internship Hunter — v2.0")
    print(f"   Cible           : Toutes entreprises IT/AI en Tunisie (avec ou sans stage)")
    print(f"   Enrichissement  : {not args.no_enrich}")
    print(f"   Contacts RH     : {not args.no_hr}")
    print(f"   Max entreprises : {args.max_companies}")
    print(f"   Fichier sortie  : {args.output}\n")

    scraper = LinkedInTunisiaScraper(
        headless=not args.no_headless,
        slow_mo=80,
    )

    companies, hr_contacts, intern_jobs = scraper.run(
        email=args.email,
        password=args.password,
        enrich=not args.no_enrich,
        find_hr=not args.no_hr,
        max_companies=args.max_companies,
    )

    export_to_excel(companies, hr_contacts, intern_jobs, args.output)

    print("\n✅ Terminé ! Ouvrez le fichier Excel pour commencer votre recherche de stage.")
    print("   💡 Astuce : Triez 'IT Companies' par colonne A (Score Stage) en ordre décroissant.")
    print("   💡 Astuce : Regardez 'Offres de Stage' pour postuler directement aux offres actives.")
    print("   💡 Astuce : Les lignes blanches/bleues = entreprises sans post — contactez-les directement !")


if __name__ == "__main__":
    main()