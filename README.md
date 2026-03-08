# Job Search Automation Script

A Python tool that reads your resume, extracts your skills and experience, then automatically searches multiple job platforms and saves the results to an Excel file.

---

## Quick Start

```bash
# 1. Clone or copy the files into a folder
cd job_search_automation/

# 2. Create a virtual environment
python -m venv venv
source venv/bin/activate        # Windows: venv\Scripts\activate

# 3. Install dependencies
pip install -r requirements.txt

# 4. (Optional) Install ChromeDriver for Selenium-based platforms
pip install webdriver-manager

# 5. Run
python job_searcher.py /path/to/your_resume.pdf
```

The script will create (or update) `job_openings.xlsx` in the current directory.

---

## Command-Line Options

```
python job_searcher.py <resume_path> [options]

positional arguments:
  resume              Path to your resume (.pdf or .txt)

optional arguments:
  --output FILE       Output Excel file (default: job_openings.xlsx)
  --max-results N     Jobs per query per platform (default: 20)
  --no-filter         Disable relevance filtering, keep all results
  --threshold 0-1     Similarity threshold for filtering (default: 0.05)
```

Examples:

```bash
# Basic run
python job_searcher.py resume.pdf

# Custom output file, more results
python job_searcher.py resume.txt --output my_jobs.xlsx --max-results 50

# Disable relevance filtering
python job_searcher.py resume.pdf --no-filter
```

---

## Environment Variables (Optional APIs)

| Variable               | Required For | How to Get                              |
|------------------------|-------------|-----------------------------------------|
| `USAJOBS_API_KEY`      | USAJobs     | https://developer.usajobs.gov/          |
| `USAJOBS_USER_AGENT`   | USAJobs     | Your email address                      |

Set them before running:
```bash
export USAJOBS_API_KEY="your_key_here"
export USAJOBS_USER_AGENT="your@email.com"
```

---

## Architecture

```
job_searcher.py
│
├── ResumeParser          — Extracts skills, titles, years of experience from PDF/text
├── QueryBuilder          — Generates optimized search queries from the parsed profile
│
├── BaseJobScraper        — Abstract base class for all platform scrapers
│   ├── RemoteOKScraper   — Public JSON API (no auth required)
│   ├── ArbeitnowScraper  — Public JSON API (no auth required)
│   ├── GitHubJobsScraper — Jobicy public API (tech-focused)
│   ├── USAJobsScraper    — US federal jobs REST API (needs API key)
│   ├── IndeedScraper     — HTML scraping
│   ├── LinkedInScraper   — HTML scraping (public search)
│   └── WellfoundScraper  — Selenium (JS-rendered, needs ChromeDriver)
│
├── JobDeduplicator       — Prevents duplicate entries using URL hash
├── RelevanceScorer       — TF-IDF cosine similarity filtering (optional)
├── ExcelManager          — Reads/writes output Excel with 3 columns
└── JobSearchOrchestrator — Wires everything together; run() is the entry point
```

### Data Flow

1. **Resume → ResumeParser → ResumeProfile** (skills, titles, tech, years)
2. **ResumeProfile → QueryBuilder → list of search queries**
3. **Each query × each platform → list[JobListing]**
4. **Deduplication → filter already-seen jobs (across runs)**
5. **Relevance scoring → drop low-match results**
6. **ExcelManager → append new rows to .xlsx**

### Output Format

The Excel file has exactly three columns:

| Company Name | Job ID | Job Link |
|---|---|---|
| Stripe | 3847201 | https://... |
| Acme Corp | abc-123 | https://... |

- The same company can appear in multiple rows (one per opening).
- Re-running the script updates the file without duplicating existing entries.

---

## How to Add a New Job Platform

1. Create a class that extends `BaseJobScraper`.
2. Set `PLATFORM = "YourPlatformName"`.
3. Implement the `search(query, max_results)` method — return `list[JobListing]`.
4. Add an instance of your class to `JobSearchOrchestrator.scrapers`.

```python
class MyBoardScraper(BaseJobScraper):
    PLATFORM = "MyBoard"

    def search(self, query: str, max_results: int = 25) -> list[JobListing]:
        soup = self._get_soup(f"https://myjobboard.com/jobs?q={query}")
        listings = []
        for card in soup.select(".job-card")[:max_results]:
            url = "https://myjobboard.com" + card.select_one("a")["href"]
            listings.append(JobListing(
                company_name=card.select_one(".company").text.strip(),
                job_id=card.get("data-id", self._make_job_id(url)),
                job_link=url,
                platform=self.PLATFORM,
            ))
        return listings
```

Then in `JobSearchOrchestrator.__init__`:
```python
self.scrapers = [
    ...existing scrapers...,
    MyBoardScraper(),   # <-- add here
]
```

The `BaseJobScraper` class provides:
- `self._get_soup(url)` — fetch HTML with rate limiting and error handling
- `self._get_json(url)` — fetch JSON with rate limiting and error handling
- `self._rate_limit()` — automatic random delay between requests
- `self._make_job_id(url)` — stable hash ID from a URL

---

## Improving Job Match Accuracy

### Current Approach
TF-IDF cosine similarity between resume text and job title/description. This works well without any external API.

### Better Options (in increasing sophistication)

**1. Sentence Transformers (easy, big improvement)**
```bash
pip install sentence-transformers
```
```python
from sentence_transformers import SentenceTransformer, util
model = SentenceTransformer("all-MiniLM-L6-v2")
resume_emb = model.encode(profile.raw_text)
job_emb = model.encode(listing.description)
score = util.cos_sim(resume_emb, job_emb).item()
```
This uses semantic similarity rather than keyword overlap — catches "React" matching "frontend development".

**2. OpenAI / Claude API scoring**
Send resume + job description to GPT-4 or Claude and ask it to score relevance 0–10. Expensive but extremely accurate.

**3. spaCy Named Entity Recognition**
Use `spaCy` to extract entities (ORG, PRODUCT, SKILL) from both resume and job descriptions for better structured comparison.

**4. Extract job descriptions**
Currently, most scrapers only get the job title (descriptions are behind JS or auth walls). Fetching full job descriptions — even partially — dramatically improves scoring.

**5. Feedback loop**
Track which jobs you applied to / got interviews for. Fine-tune scoring weights based on outcomes.

---

## Notes on Terms of Service

| Platform | Approach Used | ToS Risk |
|---|---|---|
| RemoteOK | Official public API | ✅ None |
| Arbeitnow | Official public API | ✅ None |
| Jobicy | Official public API | ✅ None |
| USAJobs | Official government API | ✅ None |
| Indeed | HTML scraping | ⚠️ Against ToS for commercial use |
| LinkedIn | HTML scraping | ⚠️ Against ToS; LinkedIn enforces this |
| Wellfound | Selenium | ⚠️ Check ToS before use |

For production or commercial use, prefer platforms with official APIs (Indeed Publisher API, LinkedIn Jobs API via partnership). The scraping implementations are included for personal/educational use.

---

## Logs

The script writes to both console and `job_search.log` in the current directory. Log level is INFO by default.

## Execute
To keep and separate environemnt for this script, run the below commands (You need to do this everytime when you open the terminal)

python -m venv venv (only first time)
source venv/bin/activate (everytime you open terminal)

# 24-hour filter OFF (default) — shows all recent jobs
python3 job_searcher.py

# 24-hour filter ON — only jobs posted in last 24 hours
python3 job_searcher.py --recent

# With options
python3 job_searcher.py --recent                        # last 24h only
python3 job_searcher.py --resume path/to/other_cv.pdf  # specific resume
python3 job_searcher.py --location "Bangalore"          # specific city
python3 job_searcher.py --recent --output today.xlsx    # combine flags

# Location default is India
parser.add_argument("--location", default="India", ...)

