"""
Job Search Automation Script
==============================
Place your resume (PDF or .txt) in the same folder as this script.
The script will automatically find it, extract your profile, and search
for matching jobs across multiple Indian job platforms.

Usage:
  python job_searcher.py                        # auto-detect resume in folder
  python job_searcher.py --resume my_cv.pdf     # specify resume explicitly
  python job_searcher.py --recent               # only jobs posted last 24h
  python job_searcher.py --output jobs.xlsx     # custom output file
  python job_searcher.py --max-results 30       # more results per query
  python job_searcher.py --location "Bangalore" # filter by city
"""

import os
import re
import time
import random
import logging
import hashlib
import argparse
from pathlib import Path
from abc import ABC, abstractmethod
from dataclasses import dataclass, field
from datetime import datetime, timezone, timedelta
from urllib.parse import quote_plus

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

# -- Optional: PDF support
try:
    import pdfplumber
    PDF_SUPPORT = True
except ImportError:
    PDF_SUPPORT = False

# -- Optional: NLP relevance scoring
try:
    from sklearn.feature_extraction.text import TfidfVectorizer
    from sklearn.metrics.pairwise import cosine_similarity
    NLP_SUPPORT = True
except ImportError:
    NLP_SUPPORT = False

# ---------------------------------------------------------------------------
# Logging
# ---------------------------------------------------------------------------
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler("job_search.log", encoding="utf-8"),
    ],
)
logger = logging.getLogger("job_searcher")


# ===========================================================================
# DATA MODELS
# ===========================================================================

@dataclass
class ResumeProfile:
    """Everything extracted from the resume."""
    raw_text: str = ""
    job_titles: list = field(default_factory=list)
    skills: list = field(default_factory=list)
    technologies: list = field(default_factory=list)
    years_of_experience: int = 0
    keywords: list = field(default_factory=list)
    seniority: str = "mid"          # "junior", "mid", "senior"
    max_exp_filter: int = 6         # reject jobs requiring more than this many years

    def all_keywords(self) -> list:
        seen, out = set(), []
        for kw in self.job_titles + self.skills + self.technologies + self.keywords:
            if kw.lower() not in seen:
                seen.add(kw.lower())
                out.append(kw)
        return out

    def primary_title(self) -> str:
        return self.job_titles[0] if self.job_titles else "Software Engineer"


@dataclass
class JobListing:
    company_name: str
    job_id: str
    job_link: str
    title: str = ""
    description: str = ""
    platform: str = ""
    location: str = ""
    posted_at: str = ""

    def unique_key(self) -> str:
        return hashlib.md5(self.job_link.encode()).hexdigest()


# ===========================================================================
# RESUME PARSER
# ===========================================================================

class ResumeParser:
    """
    Reads a PDF or .txt resume and extracts skills purely from the text —
    no hardcoded skill lists. Works for any profession, any resume.

    How it works:
      - Finds the Skills / Technologies section and parses every token in it
      - Extracts job titles using a structural regex (role + function + level)
      - Counts years of experience from explicit mentions and date ranges
      - Detects seniority from title words and YoE
    """

    # Only used for seniority detection — not for skill extraction
    SENIOR_SIGNALS = {"senior", "sr.", "lead", "principal", "staff", "head", "architect", "director"}
    JUNIOR_SIGNALS = {"junior", "jr.", "fresher", "trainee", "intern", "entry", "associate", "graduate"}

    # Section headers that typically precede skill listings in resumes
    SKILLS_SECTION_HEADERS = re.compile(
        r"(?i)^(skills?|technical\s+skills?|technologies|tech\s+stack|"
        r"tools?\s*(&|and)?\s*technologies|competencies|expertise|"
        r"programming|languages?|core\s+skills?|key\s+skills?|"
        r"tools?\s*&\s*devops|devops|frameworks?|platforms?)\s*[:\-]?\s*$",
        re.MULTILINE,
    )

    # Noise words to strip out of skill tokens
    SKIP_WORDS = {
        "and", "or", "with", "using", "the", "a", "an", "in", "of", "to",
        "for", "on", "at", "by", "as", "is", "are", "was", "were", "be",
        "i", "my", "we", "our", "etc", "including", "such", "like",
        "experience", "knowledge", "proficiency", "familiarity", "understanding",
        "basic", "intermediate", "advanced", "expert", "proficient",
        "exposure", "familiar", "working", "good",
    }

    # Job title structural pattern — works for any domain
    TITLE_PATTERN = re.compile(
        r"(?i)\b(senior|junior|lead|principal|staff|associate|mid|entry.level)?\s*"
        r"([a-z]+(?:\s+[a-z]+){0,3}?)\s*"
        r"(engineer|developer|architect|scientist|analyst|programmer|"
        r"consultant|specialist|manager|designer|researcher|intern)\b"
    )

    def parse(self, file_path: str) -> ResumeProfile:
        path = Path(file_path)
        if not path.exists():
            raise FileNotFoundError(f"Resume not found: {file_path}")

        logger.info("Parsing resume: %s", path.name)

        if path.suffix.lower() == ".pdf":
            text = self._read_pdf(path)
        else:
            text = path.read_text(encoding="utf-8", errors="ignore")

        if not text.strip():
            raise ValueError("Could not extract text from resume. Try saving as .txt.")

        profile = ResumeProfile(raw_text=text)
        profile.skills, profile.technologies = self._extract_skills(text)
        profile.job_titles = self._extract_titles(text)
        profile.years_of_experience = self._extract_yoe(text)
        profile.keywords = profile.skills + profile.technologies
        profile.seniority = self._detect_seniority(text, profile.years_of_experience)
        profile.max_exp_filter = self._calc_max_exp_filter(profile.years_of_experience)

        logger.info("  Titles   : %s", profile.job_titles[:3])
        logger.info("  Skills   : %s", profile.skills[:8])
        logger.info("  Tech     : %s", profile.technologies[:8])
        logger.info("  YoE      : %d years", profile.years_of_experience)
        logger.info("  Seniority: %s", profile.seniority)
        logger.info("  Max exp filter: %d years", profile.max_exp_filter)

        return profile

    # ---- Private helpers ----

    def _read_pdf(self, path: Path) -> str:
        if not PDF_SUPPORT:
            raise ImportError(
                "pdfplumber not installed. Run: pip install pdfplumber\n"
                "Or save your resume as a .txt file."
            )
        pages = []
        with pdfplumber.open(path) as pdf:
            for page in pdf.pages:
                t = page.extract_text()
                if t:
                    pages.append(t)
        return "\n".join(pages)

    def _extract_skills(self, text: str) -> tuple:
        """
        Extracts skills purely from the resume text.

        Strategy:
          1. Find lines that look like skills sections (Skills:, Technologies:, etc.)
          2. Collect all tokens from those sections until the next section header
          3. Also scan the entire text for inline skill patterns
             (e.g. "proficient in Python and Django")
          4. Return (skills, technologies) split by token length heuristic:
             single short tokens = technologies, multi-word = skills/concepts
        """
        lines = text.split("\n")
        collected = set()

        # Pass 1: extract from dedicated skills sections
        in_skills_section = False
        for line in lines:
            stripped = line.strip()

            if self.SKILLS_SECTION_HEADERS.match(stripped):
                in_skills_section = True
                continue

            # Stop at next major section header (all caps line, or known headers)
            if in_skills_section and self._is_section_header(stripped):
                in_skills_section = False

            if in_skills_section and stripped:
                for token in self._tokenise_skill_line(stripped):
                    collected.add(token)

        # Pass 2: inline patterns anywhere in the text
        # Matches: "experience in X", "proficient in X, Y and Z",
        #          "worked with X", "built using X"
        inline_patterns = [
            r"(?:experience|proficient|skilled|expertise|knowledge)\s+(?:in|with)\s+([^.\n]{3,80})",
            r"(?:built|developed|implemented|worked)\s+(?:in|with|using)\s+([^.\n]{3,60})",
            r"(?:programming|languages?)\s*[:\-]\s*([^.\n]{3,80})",
            r"(?:tools?|frameworks?|technologies)\s*[:\-]\s*([^.\n]{3,80})",
        ]
        for pat in inline_patterns:
            for m in re.finditer(pat, text, re.I):
                for token in self._tokenise_skill_line(m.group(1)):
                    collected.add(token)

        # Pass 3: look for comma/slash separated lists that follow a colon on any line
        # e.g. "Programming: C, C++, Python, Java"
        for m in re.finditer(r"[A-Za-z /&]+:\s*([^\n]{5,150})", text):
            for token in self._tokenise_skill_line(m.group(1)):
                collected.add(token)

        # Split into technologies (short, single tokens) vs skills (multi-word concepts)
        technologies = sorted(t for t in collected if len(t.split()) <= 2 and len(t) >= 2)
        skills = sorted(t for t in collected if len(t.split()) > 2)

        return skills, technologies

    def _tokenise_skill_line(self, line: str) -> list:
        """
        Splits a line of skills into individual tokens.
        Handles comma, pipe, slash, bullet, and parenthetical separators.
        """
        # Strip leading section-label prefix e.g. "Programming: C, C++, Python" -> "C, C++, Python"
        line = re.sub(r"^[A-Za-z /&]+:\s*", "", line)
        # Remove bracketed qualifiers like "(basic)", "(familiar)"
        line = re.sub(r"\([^)]*\)", "", line)
        # Split on common separators
        parts = re.split(r"[,|/•·\t]+|\s{2,}", line)
        result = []
        for part in parts:
            token = part.strip().strip("-–").strip()
            # Normalise whitespace
            token = re.sub(r"\s+", " ", token)
            token_lower = token.lower()
            # Strip trailing punctuation and stray symbols
            token = token.rstrip(".,;:-&").strip()
            token_lower = token.lower()
            if (
                token
                and len(token) >= 2
                and len(token) <= 40
                and token_lower not in self.SKIP_WORDS
                and not token.isdigit()
                and re.search(r"[a-zA-Z]", token)      # must contain at least one letter
                and not re.fullmatch(r"[A-Z]{1,2}", token)  # reject bare 1-2 letter acronyms (CD, CI, AI standalone)
                and not token.startswith("&")
            ):
                result.append(token)
        return result

    def _is_section_header(self, line: str) -> bool:
        """Heuristic: a line is a section header if it's short, has no punctuation mid-line,
        and is either ALL CAPS or matches common resume section names."""
        if not line or len(line) > 60:
            return False
        if line.isupper() and len(line.split()) <= 5:
            return True
        section_names = re.compile(
            r"(?i)^(experience|education|projects?|publications?|certifications?|"
            r"awards?|achievements?|summary|objective|profile|work history|"
            r"employment|internship|volunteer|references?)\s*[:\-]?\s*$"
        )
        return bool(section_names.match(line.strip()))

    def _extract_titles(self, text: str) -> list:
        found, seen = [], set()
        # Focus on lines that look like job title lines (short, not full sentences)
        for line in text.split("\n"):
            line = line.strip()
            # Skip long lines (likely bullet points / sentences, not titles)
            if len(line) > 80:
                continue
            for m in self.TITLE_PATTERN.finditer(line):
                title = " ".join(m.group(0).split()).strip()
                key = title.lower()
                # Reject if the match is preceded by all-caps noise (e.g. "RAZA Software Engineer")
                start = m.start()
                prefix = line[:start].strip()
                if prefix and (prefix.isupper() or len(prefix.split()) > 2):
                    continue
                if key not in seen and 6 < len(title) <= 50:
                    seen.add(key)
                    found.append(title)
        # Prefer shorter non-redundant titles
        result = []
        for t in found:
            if not any(t.lower() in other.lower() and t != other for other in found):
                result.append(t)
        return result[:5]

    def _extract_yoe(self, text: str) -> int:
        patterns = [
            r"(\d+)\+?\s*(?:years?|yrs?)\s*(?:of\s*)?(?:hands.on\s*)?(?:industry\s*)?(?:experience|exp)",
            r"(?:experience|exp)\s*(?:of\s*)?(\d+)\+?\s*(?:years?|yrs?)",
        ]
        found = []
        for pat in patterns:
            for m in re.finditer(pat, text, re.I):
                try:
                    found.append(int(m.group(1)))
                except Exception:
                    pass
        # Count from employment date ranges
        date_ranges = re.findall(r"(\d{4})\s*[–\-]\s*(?:(\d{4})|present|current|now)", text, re.I)
        current_year = datetime.now().year
        total_months = 0
        for start_yr, end_yr in date_ranges:
            end = int(end_yr) if end_yr else current_year
            start = int(start_yr)
            if 1990 < start <= current_year and start <= end <= current_year + 1:
                total_months += (end - start) * 12
        if total_months > 0:
            found.append(total_months // 12)
        return max(found, default=0)

    def _detect_seniority(self, text: str, yoe: int) -> str:
        text_lower = text.lower()
        if any(w in text_lower for w in self.SENIOR_SIGNALS):
            return "senior"
        if any(w in text_lower for w in self.JUNIOR_SIGNALS):
            return "junior"
        if yoe >= 5:
            return "senior"
        if yoe >= 2:
            return "mid"
        return "junior"

    def _calc_max_exp_filter(self, yoe: int) -> int:
        if yoe == 0:
            return 2
        return yoe + 3


# ===========================================================================
# QUERY BUILDER
# ===========================================================================

class QueryBuilder:
    """
    Builds India-specific search queries from a parsed ResumeProfile.
    Generates varied queries to maximise coverage across platforms.
    """

    def build(self, profile: ResumeProfile, location: str = "India") -> list:
        queries = []
        seen = set()

        def add(q: str):
            q = q.strip()
            if q and q.lower() not in seen:
                seen.add(q.lower())
                queries.append(q)

        primary = profile.primary_title().title()
        top_tech = profile.technologies[:3]

        # Detect programming language tokens dynamically:
        # short, no-space tokens that look like language names (Python, C++, Java)
        # Exclude tools/platforms that make poor "X Developer" queries
        non_lang_tokens = {
            "aws", "azure", "gcp", "git", "docker", "linux", "unix",
            "agile", "scrum", "jira", "confluence", "postman", "jmeter",
            "sql", "nosql", "nlp", "cnns", "debugging", "ownership",
            "testing", "integration", "optimization", "communication",
            "management", "validation", "collaboration", "monitoring",
        }
        top_langs = [
            t for t in profile.technologies
            if len(t) <= 12
            and " " not in t
            and re.search(r"[a-zA-Z]", t)
            and not t[0].islower()
            and t.lower() not in non_lang_tokens
        ][:3]

        # Core title queries
        add(f"{primary} {location}")

        # Seniority-aware variants
        if profile.seniority == "junior":
            add(f"Junior {primary} {location}")
            add(f"Associate {primary} {location}")
            add(f"Entry Level {primary} {location}")
        elif profile.seniority == "mid":
            add(f"{primary} {location}")
            add(f"Software Developer {location}")
        elif profile.seniority == "senior":
            add(f"Senior {primary} {location}")
            add(f"Lead {primary} {location}")

        # Technology-specific queries
        for lang in top_langs[:2]:
            add(f"{lang.upper() if len(lang) <= 3 else lang.title()} Developer {location}")
            add(f"{lang.upper() if len(lang) <= 3 else lang.title()} {primary} {location}")

        # Combined tech query
        if top_tech:
            tech_str = " ".join(t.upper() if len(t) <= 3 else t.title() for t in top_tech[:2])
            add(f"{primary} {tech_str} {location}")

        # Backend/systems fallback
        tech_lower = [t.lower() for t in profile.technologies]
        if any(t in tech_lower for t in ["c++", "c", "python", "java"]):
            add(f"Backend Engineer {location}")
            add(f"Backend Developer {location}")

        logger.info("Generated %d queries: %s", len(queries), queries)
        return queries[:8]   # cap at 8 to avoid excessive runtime


# ===========================================================================
# RELEVANCE FILTER
# ===========================================================================

class JobRelevanceFilter:
    """
    Multi-stage filter built dynamically from the parsed ResumeProfile.

    Stage 1: Reject blacklisted title words based on seniority
    Stage 2: India location check
    Stage 3: Must contain at least one core skill from resume
    Stage 4: Reject if required experience exceeds profile's max
    Stage 5: TF-IDF or keyword overlap score threshold
    """

    # Roles that are always irrelevant regardless of profile
    ALWAYS_BLACKLIST = [
        "qa engineer", "test engineer", "quality assurance", "sdet",
        "product manager", "project manager", "program manager",
        "scrum master", "agile coach", "technical writer",
        "sales engineer", "marketing", "business analyst",
        "accountant", "finance", "hr ", "human resource",
        "graphic designer", "content writer", "technical recruiter",
        "data entry", "customer support", "customer success",
        "ui/ux designer", "ux researcher",
    ]

    SENIOR_BLACKLIST = ["director", "vp ", "vice president", "cto", "cso", "head of"]
    JUNIOR_BLACKLIST = ["senior", "sr.", "lead", "principal", "staff"]

    INDIA_KEYWORDS = [
        "india", "bangalore", "bengaluru", "mumbai", "pune", "hyderabad",
        "chennai", "delhi", "noida", "gurgaon", "gurugram", "kolkata",
        "ahmedabad", "kochi", "cochin", "jaipur", "indore", "chandigarh",
        "remote india", "pan india", "india remote",
    ]

    NON_INDIA_COUNTRIES = [
        "united states", " usa", "us only", "united kingdom", " uk ",
        "uk only", "germany", "canada", "australia", "singapore",
        "dubai", "uae", "netherlands", "france", "spain", "italy",
        "sweden", "norway", "denmark", "poland", "japan", "korea",
    ]

    def __init__(self, profile: ResumeProfile, threshold: float = 0.06):
        self.profile = profile
        self.threshold = threshold
        self.resume_text = " ".join(profile.all_keywords() + [profile.raw_text[:3000]])

        # Build seniority-aware blacklist
        self.blacklist = list(self.ALWAYS_BLACKLIST)
        if profile.seniority in ("junior", "mid"):
            self.blacklist += self.SENIOR_BLACKLIST
        if profile.seniority == "senior":
            self.blacklist += self.JUNIOR_BLACKLIST

        # must_have: at least one of these must appear in the job text
        self.must_have = [t.lower() for t in profile.technologies[:6] + profile.skills[:4]]
        if profile.job_titles:
            self.must_have += [t.lower() for t in profile.job_titles[:2]]

    def is_relevant(self, job: JobListing) -> tuple:
        combined = f"{job.title} {job.description} {job.location}".lower()
        title_lower = job.title.lower()

        # Stage 1: title blacklist
        for word in self.blacklist:
            if word in title_lower:
                return False, f"blacklisted title: '{word}'"

        # Stage 2: India location
        loc_text = f"{job.location} {job.job_link}".lower()
        if any(c in loc_text for c in self.NON_INDIA_COUNTRIES):
            return False, "non-India country in location"
        has_india = any(kw in loc_text for kw in self.INDIA_KEYWORDS)
        is_remote = "remote" in loc_text and not any(c in loc_text for c in self.NON_INDIA_COUNTRIES)
        if not has_india and not is_remote and job.location.strip():
            return False, f"not in India: '{job.location}'"

        # Stage 3: must contain at least one core skill
        if self.must_have and not any(kw in combined for kw in self.must_have):
            return False, "none of the resume's core skills found"

        # Stage 4: experience requirement check
        exp = self._extract_required_exp(combined)
        if exp is not None and exp > self.profile.max_exp_filter:
            return False, f"requires {exp}+ yrs (your max filter: {self.profile.max_exp_filter})"

        # Stage 5: relevance score
        score = self._score(combined)
        if score < self.threshold:
            return False, f"low relevance score ({score:.3f})"

        return True, f"score={score:.3f}"

    def filter(self, listings: list) -> list:
        kept = []
        for job in listings:
            ok, reason = self.is_relevant(job)
            if ok:
                kept.append(job)
            else:
                logger.debug("  SKIP [%s] '%s' -- %s", job.platform, job.title, reason)
        return kept

    def _extract_required_exp(self, text: str):
        patterns = [
            r"(\d+)\+?\s*(?:years?|yrs?)[\s\w]{0,20}experience",
            r"experience[\s\w]{0,20}(\d+)\+?\s*(?:years?|yrs?)",
            r"minimum\s+(\d+)\s*(?:years?|yrs?)",
            r"at\s+least\s+(\d+)\s*(?:years?|yrs?)",
            r"(\d+)\s*[-to]+\s*\d+\s*years?",
        ]
        found = []
        for pat in patterns:
            for m in re.finditer(pat, text, re.I):
                try:
                    found.append(int(m.group(1)))
                except Exception:
                    pass
        return min(found) if found else None

    def _score(self, job_text: str) -> float:
        if NLP_SUPPORT:
            try:
                vec = TfidfVectorizer(stop_words="english", max_features=500)
                tfidf = vec.fit_transform([self.resume_text, job_text])
                return float(cosine_similarity(tfidf[0:1], tfidf[1:2])[0][0])
            except Exception:
                pass
        hits = sum(1 for kw in self.profile.all_keywords() if kw.lower() in job_text)
        return min(hits / max(len(self.profile.all_keywords()), 1), 1.0)


# ===========================================================================
# POSTED DATE FILTER
# ===========================================================================

class PostedDateFilter:
    """
    Keeps only jobs posted within the last 24 hours.
    If no date is found on the card, the job is kept (platform URL params
    already filtered by date at source).

    Enable/disable via --recent flag at runtime.
    """

    ACCEPT_PATTERNS = [
        r"just now", r"today", r"moments? ago",
        r"\d+\s*(?:minute|min|hour|hr)s?\s*ago",
        r"^1\s*day\s*ago", r"yesterday",
    ]
    REJECT_PATTERNS = [
        r"([2-9]|\d{2,})\s*days?\s*ago",
        r"[1-9]\d*\s*weeks?\s*ago",
        r"[1-9]\d*\s*months?\s*ago",
        r"30\+\s*days",
    ]

    def __init__(self):
        self._accept = [re.compile(p, re.I) for p in self.ACCEPT_PATTERNS]
        self._reject = [re.compile(p, re.I) for p in self.REJECT_PATTERNS]

    def is_recent(self, job: JobListing) -> bool:
        raw = (job.posted_at or "").strip()
        if not raw:
            return True   # no date info — trust platform filter

        # ISO datetime (LinkedIn gives "2026-02-22T10:30:00.000Z")
        iso = re.search(r"(\d{4}-\d{2}-\d{2}T\d{2}:\d{2})", raw)
        if iso:
            try:
                posted = datetime.fromisoformat(iso.group(1)).replace(tzinfo=timezone.utc)
                return posted >= datetime.now(timezone.utc) - timedelta(hours=24)
            except Exception:
                pass

        # Date-only string
        d = re.search(r"(\d{4}-\d{2}-\d{2})", raw)
        if d:
            try:
                posted = datetime.strptime(d.group(1), "%Y-%m-%d").replace(tzinfo=timezone.utc)
                return posted >= datetime.now(timezone.utc) - timedelta(hours=24)
            except Exception:
                pass

        if any(p.search(raw) for p in self._reject):
            return False
        if any(p.search(raw) for p in self._accept):
            return True
        return True   # unknown format — keep

    def filter(self, listings: list) -> list:
        kept = []
        for job in listings:
            if self.is_recent(job):
                kept.append(job)
            else:
                logger.debug("  SKIP (old) posted='%s' [%s]", job.posted_at, job.title)
        return kept


# ===========================================================================
# DEDUPLICATOR
# ===========================================================================

class JobDeduplicator:
    def __init__(self, seen_keys: set = None):
        self._seen: set = seen_keys or set()

    def is_duplicate(self, listing: JobListing) -> bool:
        key = listing.unique_key()
        if key in self._seen:
            return True
        self._seen.add(key)
        return False

    def filter(self, listings: list) -> list:
        return [j for j in listings if not self.is_duplicate(j)]


# ===========================================================================
# BASE SCRAPER
# ===========================================================================

class BaseJobScraper(ABC):
    """
    To add a new platform:
      1. Subclass BaseJobScraper
      2. Set PLATFORM = "Name"
      3. Implement search(query, max_results) -> list[JobListing]
      4. Add instance to JobSearchOrchestrator.scrapers
    """
    PLATFORM: str = "Unknown"
    REQUEST_DELAY = (2.0, 4.0)
    HEADERS = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/122.0.0.0 Safari/537.36"
        ),
        "Accept-Language": "en-US,en;q=0.9",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    }

    def __init__(self):
        self.session = requests.Session()
        self.session.headers.update(self.HEADERS)
        self.logger = logging.getLogger(f"scraper.{self.PLATFORM}")

    @abstractmethod
    def search(self, query: str, max_results: int = 25) -> list:
        pass

    def _get_soup(self, url: str, **kwargs) -> BeautifulSoup:
        self._rate_limit()
        try:
            resp = self.session.get(url, timeout=15, **kwargs)
            resp.raise_for_status()
            return BeautifulSoup(resp.text, "html.parser")
        except requests.RequestException as exc:
            self.logger.warning("Request failed: %s", exc)
            return BeautifulSoup("", "html.parser")

    def _get_json(self, url: str, **kwargs):
        self._rate_limit()
        try:
            resp = self.session.get(url, timeout=15, **kwargs)
            resp.raise_for_status()
            return resp.json()
        except Exception as exc:
            self.logger.warning("JSON failed: %s", exc)
            return {}

    def _rate_limit(self):
        time.sleep(random.uniform(*self.REQUEST_DELAY))

    def _make_job_id(self, url: str) -> str:
        return hashlib.md5(url.encode()).hexdigest()[:12]


# ===========================================================================
# JOB DETAIL FETCHER — extracts real Job ID from the job page
# ===========================================================================

class JobDetailFetcher:
    """
    Visits each job page to extract the real Job ID assigned by the company
    (e.g. "082025/06", "JR-12345", "REQ-987654").
    Falls back to URL extraction, then a short hash.
    """

    HEADERS = {
        "User-Agent": (
            "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/122.0.0.0 Safari/537.36"
        ),
    }

    PAGE_ID_PATTERNS = [
        r"job\s*id[:\s]+([A-Z0-9][\w\-/]{2,30})",
        r"job\s*ref(?:erence)?[:\s]+([A-Z0-9][\w\-/]{2,30})",
        r"requisition\s*(?:id|#)?[:\s]+([A-Z0-9][\w\-/]{2,30})",
        r"req(?:uisition)?\s*(?:id|#)?[:\s]+([A-Z0-9][\w\-/]{2,30})",
        r"posting\s*id[:\s]+([A-Z0-9][\w\-/]{2,30})",
        r"position\s*id[:\s]+([A-Z0-9][\w\-/]{2,30})",
        r"reference\s*(?:no|number|#)?[:\s]+([A-Z0-9][\w\-/]{2,30})",
    ]

    URL_ID_PATTERNS = [
        r"/jobs?/(?:view|detail|listing|opening)/([A-Za-z0-9_\-]+)",
        r"[?&]jk=([A-Za-z0-9]+)",
        r"[?&]jobId=([A-Za-z0-9_\-]+)",
        r"[?&]job_id=([A-Za-z0-9_\-]+)",
        r"/(\d{6,15})(?:[/?#]|$)",
        r"-(\d{5,12})(?:\.html)?$",
    ]

    def __init__(self, delay: tuple = (1.5, 3.0)):
        self.session = requests.Session()
        self.session.headers.update(self.HEADERS)
        self.delay = delay

    def enrich_listings(self, listings: list, max_page_fetch: int = 50) -> list:
        """Add real Job IDs to listings. Visits pages for first max_page_fetch jobs."""
        for i, job in enumerate(listings):
            try:
                if re.match(r"^\d{5,15}$", job.job_id or ""):
                    continue   # already a real numeric ID (LinkedIn, RemoteOK)
                url_id = self._id_from_url(job.job_link)
                if url_id:
                    job.job_id = url_id
                    continue
                if i < max_page_fetch:
                    page_id = self._id_from_page(job.job_link)
                    if page_id:
                        job.job_id = page_id
                        continue
                job.job_id = hashlib.md5(job.job_link.encode()).hexdigest()[:10].upper()
            except Exception:
                job.job_id = hashlib.md5(job.job_link.encode()).hexdigest()[:10].upper()
        return listings

    def _id_from_url(self, url: str) -> str:
        for pat in self.URL_ID_PATTERNS:
            m = re.search(pat, url, re.I)
            if m and len(m.group(1)) >= 4:
                return m.group(1)
        return ""

    def _id_from_page(self, url: str) -> str:
        try:
            time.sleep(random.uniform(*self.delay))
            resp = self.session.get(url, timeout=12)
            resp.raise_for_status()
            soup = BeautifulSoup(resp.text, "html.parser")
            for tag in soup(["script", "style"]):
                tag.decompose()
            text = soup.get_text(separator=" ", strip=True)
            for pat in self.PAGE_ID_PATTERNS:
                m = re.search(pat, text, re.I)
                if m:
                    c = m.group(1).strip()
                    if 3 <= len(c) <= 30 and " " not in c:
                        return c
        except Exception:
            pass
        return ""


# ===========================================================================
# PLATFORM SCRAPERS
# ===========================================================================

class NaukriScraper(BaseJobScraper):
    """
    Naukri.com — uses their v3 REST API with proper browser headers and cookies.
    The 406 error was caused by missing Accept header and no session cookie.
    Fix: warm up with homepage visit first, then call API with correct headers.
    """
    PLATFORM = "Naukri"
    API_URL = "https://www.naukri.com/jobapi/v3/search"

    def __init__(self):
        super().__init__()
        self.session.headers.update({
            "appid": "109",
            "systemid": "Naukri",
            "Accept": "application/json",
            "Content-Type": "application/json",
            "Referer": "https://www.naukri.com/",
            "Origin": "https://www.naukri.com",
            "sec-fetch-site": "same-origin",
            "sec-fetch-mode": "cors",
            "sec-fetch-dest": "empty",
        })
        self._warmed_up = False

    def _warm_up(self):
        if self._warmed_up:
            return
        try:
            self.session.get("https://www.naukri.com/", timeout=10)
            self._warmed_up = True
            time.sleep(random.uniform(1.0, 2.0))
        except Exception:
            pass

    def search(self, query: str, max_results: int = 25) -> list:
        self._warm_up()
        listings = []
        clean = re.sub(r"\s+india\s*$", "", query, flags=re.I).strip()
        params = {
            "noOfResults": max_results,
            "urlType": "search_by_keyword",
            "searchType": "adv",
            "keyword": clean,
            "location": "india",
            "experience": "0,4",
            "src": "jobsearchDesk",
            "latLong": "",
            "seoKey": "",
            "clusters": "false",
            "fields": "all",
        }
        data = self._get_json(self.API_URL, params=params)
        jobs = data.get("jobDetails", []) if isinstance(data, dict) else []

        for job in jobs[:max_results]:
            title   = job.get("title", "")
            company = job.get("companyName", "Unknown")
            job_id  = str(job.get("jobId", ""))
            href    = job.get("jdURL", "") or f"https://www.naukri.com/job-listings-{job_id}"
            placeholders = job.get("placeholders", [])
            location = placeholders[0].get("label", "India") if placeholders else "India"
            posted_at = job.get("footerPlaceholderLabel", "")
            if not href or not title:
                continue
            if not href.startswith("http"):
                href = "https://www.naukri.com" + href
            listings.append(JobListing(
                company_name=company,
                job_id=job_id or self._make_job_id(href),
                job_link=href,
                title=title,
                description=job.get("jobDescription", ""),
                location=location,
                posted_at=posted_at,
                platform=self.PLATFORM,
            ))

        self.logger.info("Naukri -> %d for '%s'", len(listings), query)
        return listings


class LinkedInIndiaScraper(BaseJobScraper):
    """LinkedIn Jobs — India only, last 24 hours."""
    PLATFORM = "LinkedIn"
    SEARCH_URL = "https://www.linkedin.com/jobs/search/"

    def search(self, query: str, max_results: int = 25) -> list:
        listings = []
        start = 0
        clean = re.sub(r"\s+india\s*$", "", query, flags=re.I).strip()

        while len(listings) < max_results:
            params = {
                "keywords": clean,
                "location": "India",
                "geoId": "102713980",
                "f_TPR": "r86400",    # last 24 hours
                "start": start,
            }
            soup = self._get_soup(self.SEARCH_URL, params=params)
            cards = soup.select("div.base-card, li.result-card")
            if not cards:
                break

            for card in cards:
                link_el = card.select_one("a.base-card__full-link, a.result-card__full-card-link")
                company_el = card.select_one("h4.base-search-card__subtitle, span.result-card__subtitle")
                title_el = card.select_one("h3.base-search-card__title, span.result-card__title")
                location_el = card.select_one("span.job-search-card__location, span.result-card__location")
                time_el = card.select_one("time, span.job-search-card__listdate")

                if not link_el:
                    continue
                href = link_el.get("href", "").split("?")[0]
                id_match = re.search(r"/jobs/view/(\d+)", href)
                posted_at = ""
                if time_el:
                    posted_at = time_el.get("datetime", "") or time_el.text.strip()

                listings.append(JobListing(
                    company_name=(company_el.text.strip() if company_el else "Unknown"),
                    job_id=(id_match.group(1) if id_match else self._make_job_id(href)),
                    job_link=href,
                    title=(title_el.text.strip() if title_el else ""),
                    location=(location_el.text.strip() if location_el else "India"),
                    posted_at=posted_at,
                    platform=self.PLATFORM,
                ))
                if len(listings) >= max_results:
                    break

            start += 25
            if start >= 75:
                break

        self.logger.info("LinkedIn -> %d for '%s'", len(listings), query)
        return listings


class IndeedIndiaScraper(BaseJobScraper):
    """
    Indeed India — bypasses 403 by mimicking a real browser session.
    First fetches the homepage to get cookies, then searches.
    Falls back gracefully if blocked.
    """
    PLATFORM = "Indeed"
    HOME_URL = "https://in.indeed.com"
    SEARCH_URL = "https://in.indeed.com/jobs"

    def __init__(self):
        super().__init__()
        # More complete browser headers to avoid 403
        self.session.headers.update({
            "User-Agent": (
                "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/122.0.0.0 Safari/537.36"
            ),
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8",
            "Accept-Encoding": "gzip, deflate, br",
            "Accept-Language": "en-IN,en;q=0.9",
            "Referer": "https://in.indeed.com/",
            "sec-ch-ua": '"Chromium";v="122", "Not(A:Brand";v="24", "Google Chrome";v="122"',
            "sec-ch-ua-mobile": "?0",
            "sec-ch-ua-platform": '"macOS"',
            "sec-fetch-dest": "document",
            "sec-fetch-mode": "navigate",
            "sec-fetch-site": "same-origin",
            "upgrade-insecure-requests": "1",
        })
        self._warmed_up = False

    def _warm_up(self):
        """Visit homepage first to get cookies — avoids 403 on direct search."""
        if self._warmed_up:
            return
        try:
            self.session.get(self.HOME_URL, timeout=10)
            self._warmed_up = True
            time.sleep(random.uniform(1.5, 2.5))
        except Exception:
            pass

    def search(self, query: str, max_results: int = 25) -> list:
        self._warm_up()
        listings = []
        start = 0
        clean = re.sub(r"\s+india\s*$", "", query, flags=re.I).strip()

        while len(listings) < max_results:
            params = {"q": clean, "l": "India", "fromage": "1", "start": start}
            soup = self._get_soup(self.SEARCH_URL, params=params)
            # Try multiple card selectors — Indeed changes these frequently
            cards = (
                soup.select("div.job_seen_beacon") or
                soup.select("td.resultContent") or
                soup.select("div[data-testid='jobCard']") or
                soup.select("li[class*='job-result']")
            )
            if not cards:
                self.logger.info("Indeed India: no cards found (blocked or no results).")
                break

            for card in cards:
                # Try multiple title selectors
                title_el = (
                    card.select_one("h2.jobTitle a") or
                    card.select_one("a[data-jk]") or
                    card.select_one("[data-testid='job-title'] a") or
                    card.select_one("h2 a")
                )
                company_el = (
                    card.select_one("span.companyName") or
                    card.select_one("[data-testid='company-name']") or
                    card.select_one("span[class*='company']")
                )
                location_el = (
                    card.select_one("div.companyLocation") or
                    card.select_one("[data-testid='text-location']") or
                    card.select_one("div[class*='location']")
                )
                date_el = (
                    card.select_one("span.date") or
                    card.select_one("[data-testid='myJobsStateDate']") or
                    card.select_one("span[class*='date']")
                )

                if not title_el:
                    continue
                jk = (
                    title_el.get("data-jk") or
                    card.get("data-jk") or
                    card.select_one("[data-jk]") and card.select_one("[data-jk]").get("data-jk", "") or
                    ""
                )
                if not jk:
                    href = title_el.get("href", "")
                    jk_match = re.search(r"jk=([a-z0-9]+)", href)
                    jk = jk_match.group(1) if jk_match else self._make_job_id(href)

                listings.append(JobListing(
                    company_name=(company_el.text.strip() if company_el else "Unknown"),
                    job_id=str(jk),
                    job_link=f"https://in.indeed.com/viewjob?jk={jk}",
                    title=title_el.text.strip(),
                    location=(location_el.text.strip() if location_el else "India"),
                    posted_at=(date_el.text.strip() if date_el else ""),
                    platform=self.PLATFORM,
                ))
                if len(listings) >= max_results:
                    break

            start += 10
            if start >= 50:
                break

        self.logger.info("Indeed India -> %d for '%s'", len(listings), query)
        return listings


class TimesJobsScraper(BaseJobScraper):
    """
    TimesJobs.com — uses their public RSS feed which is stable and bypasses
    the SSL cert issue entirely on Mac. No HTML parsing needed.
    RSS: https://www.timesjobs.com/jobfeed/rss?Keywords=...&Location=India
    """
    PLATFORM = "TimesJobs"
    RSS_URL = "https://www.timesjobs.com/jobfeed/rss"

    def search(self, query: str, max_results: int = 25) -> list:
        listings = []
        clean = re.sub(r"\s+india\s*$", "", query, flags=re.I).strip()
        import urllib3
        urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
        url = (
            f"{self.RSS_URL}?Keywords={quote_plus(clean)}"
            f"&Location=India&postDateRange=1"
        )
        self._rate_limit()
        try:
            resp = self.session.get(url, timeout=15, verify=False)
            resp.raise_for_status()
            feed = BeautifulSoup(resp.text, "xml")
        except Exception as exc:
            self.logger.warning("TimesJobs RSS failed: %s", exc)
            return listings

        for item in feed.select("item")[:max_results]:
            title_el   = item.find("title")
            link_el    = item.find("link")
            company_el = item.find("source") or item.find("author")
            pubdate_el = item.find("pubDate")
            desc_el    = item.find("description")
            if not title_el or not link_el:
                continue
            href = link_el.text.strip()
            m = re.search(r'jobId=([\w-]+)|-?(\d{7,})/?$', href)
            job_id = (m.group(1) or m.group(2)) if m else self._make_job_id(href)
            listings.append(JobListing(
                company_name=(company_el.text.strip() if company_el else "Unknown"),
                job_id=job_id,
                job_link=href,
                title=title_el.text.strip(),
                description=(desc_el.text.strip()[:200] if desc_el else ""),
                location="India",
                posted_at=(pubdate_el.text.strip() if pubdate_el else ""),
                platform=self.PLATFORM,
            ))

        self.logger.info("TimesJobs -> %d for '%s'", len(listings), query)
        return listings


class ShineJobsScraper(BaseJobScraper):
    """
    Shine.com — uses confirmed CSS selectors extracted from live page HTML.
    Card:    div.jobCardNova_bigCard__W2xn3
    Title:   h3[itemprop='name']
    Company: span.jobCardNova_bigCardTopTitleName__M_W_m
    Link:    meta[itemprop='url'] -> content attribute
    Location: div.jobCardNova_bigCardLocation__OMkI1
    Posted:  span.jobCardNova_postedData__LTERc
    """
    PLATFORM = "Shine"

    def search(self, query: str, max_results: int = 25) -> list:
        listings = []
        clean = re.sub(r"\s+india\s*$", "", query, flags=re.I).strip()
        slug = re.sub(r"[^a-z0-9]+", "-", clean.lower()).strip("-")
        url = f"https://www.shine.com/job-search/{slug}-jobs-in-india/"
        soup = self._get_soup(url)

        for card in soup.select("div.jobCardNova_bigCard__W2xn3")[:max_results]:
            title_el   = card.select_one("h3[itemprop='name']")
            company_el = card.select_one("span.jobCardNova_bigCardTopTitleName__M_W_m")
            link_el    = card.select_one("meta[itemprop='url']")
            loc_el     = card.select_one("div.jobCardNova_bigCardLocation__OMkI1")
            posted_el  = card.select_one("span.jobCardNova_postedData__LTERc")

            if not title_el or not link_el:
                continue
            href = link_el.get("content", "")
            if not href:
                continue
            if not href.startswith("http"):
                href = "https://www.shine.com" + href

            m = re.search(r"/(\d+)/?$", href)
            job_id = m.group(1) if m else self._make_job_id(href)

            listings.append(JobListing(
                company_name=(company_el.text.strip() if company_el else "Unknown"),
                job_id=job_id,
                job_link=href,
                title=title_el.text.strip(),
                location=(loc_el.text.strip() if loc_el else "India"),
                posted_at=(posted_el.text.strip() if posted_el else ""),
                platform=self.PLATFORM,
            ))

        self.logger.info("Shine -> %d for '%s'", len(listings), query)
        return listings


class GlassdoorIndiaScraper(BaseJobScraper):
    """
    Glassdoor India — uses confirmed CSS selectors extracted from live page HTML.
    The site serves full SSR HTML to proper browser requests.

    Card:    li[data-test='jobListing']
    Job ID:  data-jobid attribute on card li
    Company: span.EmployerProfile_compactEmployerName__9MGcV
    Title:   a[data-test='job-title']
    Location: div.JobCard_location__Ds1fM
    Posted:  div.JobCard_listingAge__jJsuc
    """
    PLATFORM = "Glassdoor"
    BASE_URL = "https://www.glassdoor.co.in"

    def __init__(self):
        super().__init__()
        self.session.headers.update({
            "User-Agent": (
                "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/122.0.0.0 Safari/537.36"
            ),
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
            "Accept-Language": "en-IN,en;q=0.9",
            "Accept-Encoding": "gzip, deflate, br",
            "sec-fetch-dest": "document",
            "sec-fetch-mode": "navigate",
            "sec-fetch-site": "none",
            "upgrade-insecure-requests": "1",
        })

    def search(self, query: str, max_results: int = 25) -> list:
        listings = []
        clean = re.sub(r"\s+india\s*$", "", query, flags=re.I).strip()
        kw_slug = re.sub(r"[^a-z0-9]+", "-", clean.lower()).strip("-")
        url = (
            f"{self.BASE_URL}/Job/india-{kw_slug}-jobs-"
            f"SRCH_IL.0,5_IN115_KO6,{6 + len(clean)}.htm"
        )
        soup = self._get_soup(url)

        for card in soup.select("li[data-test='jobListing']")[:max_results]:
            job_id     = card.get("data-jobid", "")
            company_el = card.select_one("span.EmployerProfile_compactEmployerName__9MGcV")
            title_el   = card.select_one("a[data-test='job-title']")
            loc_el     = card.select_one("div.JobCard_location__Ds1fM")
            posted_el  = card.select_one("div.JobCard_listingAge__jJsuc")

            if not title_el:
                continue
            href = title_el.get("href", "")
            # Strip any RTF/Word mangling from href
            href = re.sub(r"^.*?(https?://\S+)", r"\1", href)
            if href and not href.startswith("http"):
                href = self.BASE_URL + href
            if not href:
                href = f"{self.BASE_URL}/job-listing/?jl={job_id}"

            listings.append(JobListing(
                company_name=(company_el.text.strip() if company_el else "Unknown"),
                job_id=job_id or self._make_job_id(href),
                job_link=href,
                title=title_el.text.strip(),
                location=(loc_el.text.strip() if loc_el else "India"),
                posted_at=(posted_el.text.strip() if posted_el else ""),
                platform=self.PLATFORM,
            ))

        self.logger.info("Glassdoor -> %d for '%s'", len(listings), query)
        return listings


class RemoteOKScraper(BaseJobScraper):
    """RemoteOK — worldwide remote. Only passes jobs with no country restriction."""
    PLATFORM = "RemoteOK"
    API_URL = "https://remoteok.com/api"

    def search(self, query: str, max_results: int = 25) -> list:
        data = self._get_json(self.API_URL)
        if not isinstance(data, list):
            return []

        clean = re.sub(r"\s+india\s*$", "", query, flags=re.I).strip()
        terms = set(clean.lower().split())
        skip = ["usa", "us only", "uk only", "europe only", "canada only"]
        listings = []

        for job in data:
            if not isinstance(job, dict):
                continue
            text = f"{job.get('position','')} {' '.join(job.get('tags',[]))}".lower()
            if not terms.intersection(set(text.split())):
                continue
            loc = job.get("location", "").lower()
            if any(c in loc for c in skip):
                continue
            url = job.get("url") or f"https://remoteok.com/remote-jobs/{job.get('id','')}"
            listings.append(JobListing(
                company_name=job.get("company", "Unknown"),
                job_id=str(job.get("id", self._make_job_id(url))),
                job_link=url,
                title=job.get("position", ""),
                location=job.get("location", "Remote / Worldwide"),
                platform=self.PLATFORM,
            ))
            if len(listings) >= max_results:
                break

        self.logger.info("RemoteOK -> %d for '%s'", len(listings), query)
        return listings


# ===========================================================================
# EXCEL MANAGER
# ===========================================================================

class ExcelManager:
    COLUMNS = ("Company Name", "Job ID", "Job Link")

    def __init__(self, file_path: str = "job_openings.xlsx"):
        self.file_path = Path(file_path)

    def load_existing_links(self) -> set:
        if not self.file_path.exists():
            return set()
        wb = load_workbook(self.file_path)
        ws = wb.active
        return {
            str(row[2])
            for row in ws.iter_rows(min_row=2, values_only=True)
            if row and len(row) >= 3 and row[2]
        }

    def append(self, listings: list) -> int:
        existing = self.load_existing_links()

        if self.file_path.exists():
            wb = load_workbook(self.file_path)
            ws = wb.active
        else:
            wb = Workbook()
            ws = wb.active
            ws.title = "Job Openings"
            ws.append(list(self.COLUMNS))
            self._style_header(ws)

        written = 0
        for job in listings:
            if job.job_link in existing:
                continue
            ws.append([job.company_name, job.job_id, job.job_link])
            existing.add(job.job_link)
            written += 1

        for col in ws.columns:
            max_len = max((len(str(c.value or "")) for c in col), default=10)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 80)

        wb.save(self.file_path)
        logger.info("Excel: %d new rows -> %s", written, self.file_path)
        return written

    def _style_header(self, ws):
        fill = PatternFill("solid", fgColor="1F4E79")
        font = Font(bold=True, color="FFFFFF")
        for cell in ws[1]:
            cell.font = font
            cell.fill = fill
            cell.alignment = Alignment(horizontal="center")


# ===========================================================================
# RESUME AUTO-DETECT
# ===========================================================================

def find_resume(explicit_path: str = None) -> str:
    """
    Find a resume file to use:
      1. Use --resume argument if provided
      2. Auto-detect PDF/txt files in the current folder
      3. Raise an error with helpful instructions if nothing found
    """
    if explicit_path:
        if not Path(explicit_path).exists():
            raise FileNotFoundError(f"Resume not found: {explicit_path}")
        return explicit_path

    folder = Path(".")
    # Look for PDFs first, then txt files
    candidates = list(folder.glob("*.pdf")) + list(folder.glob("*.txt"))
    # Filter out obviously non-resume files
    excluded = {"job_search.log", "requirements.txt", "README.txt"}
    candidates = [f for f in candidates if f.name not in excluded]

    if not candidates:
        raise FileNotFoundError(
            "No resume found in the current folder.\n"
            "Place your resume PDF or .txt file in the same folder as job_searcher.py\n"
            "or use:  python job_searcher.py --resume /path/to/resume.pdf"
        )
    if len(candidates) == 1:
        logger.info("Auto-detected resume: %s", candidates[0].name)
        return str(candidates[0])

    # Multiple files — prefer ones with resume-like names
    resume_names = [
        f for f in candidates
        if any(kw in f.name.lower() for kw in ["resume", "cv", "curriculum"])
    ]
    chosen = resume_names[0] if resume_names else candidates[0]
    logger.info("Auto-detected resume: %s (from %d candidates)", chosen.name, len(candidates))
    return str(chosen)


# ===========================================================================
# ORCHESTRATOR
# ===========================================================================

class JobSearchOrchestrator:
    def __init__(
        self,
        output_file: str = "job_openings.xlsx",
        max_results: int = 25,
        use_date_filter: bool = False,
        location: str = "India",
    ):
        self.output_file = output_file
        self.max_results = max_results
        self.use_date_filter = use_date_filter
        self.location = location

        self.scrapers: list = [
            NaukriScraper(),
            LinkedInIndiaScraper(),
            IndeedIndiaScraper(),
            TimesJobsScraper(),
            ShineJobsScraper(),
            GlassdoorIndiaScraper(),
            RemoteOKScraper(),
        ]

        self.date_filter = PostedDateFilter()
        self.detail_fetcher = JobDetailFetcher()
        self.excel = ExcelManager(output_file)

    def run(self, resume_path: str):
        logger.info("=" * 60)

        # 1. Parse resume
        parser = ResumeParser()
        profile = parser.parse(resume_path)

        # 2. Build queries from profile
        query_builder = QueryBuilder()
        queries = query_builder.build(profile, location=self.location)

        # 3. Build relevance filter from profile
        relevance_filter = JobRelevanceFilter(profile)

        logger.info("=" * 60)
        logger.info("Starting search | Location: %s | 24h filter: %s",
                    self.location, "ON" if self.use_date_filter else "OFF")
        logger.info("=" * 60)

        # 4. Deduplication state
        existing_links = self.excel.load_existing_links()
        deduplicator = JobDeduplicator(
            {hashlib.md5(lnk.encode()).hexdigest() for lnk in existing_links}
        )

        total_written = 0

        for scraper in self.scrapers:
            platform_listings = []

            for query in queries:
                logger.info("Searching [%s] -> %s", scraper.PLATFORM, query)
                try:
                    results = scraper.search(query, max_results=self.max_results)
                    unique = deduplicator.filter(results)
                    relevant = relevance_filter.filter(unique)

                    if self.use_date_filter:
                        recent = self.date_filter.filter(relevant)
                    else:
                        recent = relevant

                    recent = self.detail_fetcher.enrich_listings(recent)
                    platform_listings.extend(recent)

                    logger.info(
                        "  found=%d | deduped=%d | relevant=%d | after_date=%d",
                        len(results), len(unique), len(relevant), len(recent),
                    )
                except Exception as exc:
                    logger.error("[%s] Error: %s", scraper.PLATFORM, exc)

            # Save after each platform — progress never lost on Ctrl+C
            if platform_listings:
                written = self.excel.append(platform_listings)
                total_written += written
                logger.info("[%s] Saved %d jobs to Excel", scraper.PLATFORM, written)
            else:
                logger.info("[%s] No relevant jobs found.", scraper.PLATFORM)

        logger.info("=" * 60)
        logger.info("DONE. Total new jobs saved: %d -> %s", total_written, self.output_file)
        return total_written


# ===========================================================================
# CLI
# ===========================================================================

def main():
    parser = argparse.ArgumentParser(
        description=(
            "Automated job search — place your resume in the same folder and run.\n"
            "Extracts your profile from the resume and searches Indian job platforms."
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument(
        "--resume", default=None,
        help="Path to resume PDF or .txt (auto-detected if not specified)"
    )
    parser.add_argument(
        "--output", default="job_openings.xlsx",
        help="Output Excel file (default: job_openings.xlsx)"
    )
    parser.add_argument(
        "--max-results", type=int, default=25,
        help="Max results per query per platform (default: 25)"
    )
    parser.add_argument(
        "--recent", action="store_true", default=False,
        help="Only show jobs posted in the last 24 hours (default: off)"
    )
    parser.add_argument(
        "--location", default="India",
        help="Job location to search (default: India)"
    )
    args = parser.parse_args()

    # Find the resume
    resume_path = find_resume(args.resume)

    JobSearchOrchestrator(
        output_file=args.output,
        max_results=args.max_results,
        use_date_filter=args.recent,
        location=args.location,
    ).run(resume_path)


if __name__ == "__main__":
    main()