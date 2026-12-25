"""
Job Scout: finds open roles at healthcare companies and scores them against your resume.

SETUP (once):   pip install pypdf python-docx
FIND JOBS:      python job_scout.py --resume my_resume.pdf
SCORE ONE JOB:  python job_scout.py --resume my_resume.pdf --job posting.txt

It reads each company's public job feed (Greenhouse, Lever, Ashby). It needs no
login, doesn't touch LinkedIn, and never applies or sends anything for you.
Your resume stays on your computer.

Results: job_matches.html (open in a browser) and job_matches.csv (open in Excel).
"""

import argparse
import csv
import html
import json
import re
import sys
import urllib.error
import urllib.request
import webbrowser
from datetime import datetime, timezone
from pathlib import Path

# ----------------------------------------------------------------------------
# SETTINGS: edit this part
# ----------------------------------------------------------------------------

# To add a company, open its careers page and click a job. The name in the
# address is what goes here:
#   job-boards.greenhouse.io/NAME/...   jobs.lever.co/NAME/...   jobs.ashbyhq.com/NAME/...
COMPANIES = {
    "greenhouse": {
        "machinifyinc": "Machinify",
        "garnerhealth": "Garner Health",
        "omadahealth": "Omada Health",
        "twinhealth": "Twin Health",
        "natera": "Natera",
        "caredxinc": "CareDx",
        "cloverhealth": "Clover Health",
        "komodohealth": "Komodo Health",
        "zocdoc": "Zocdoc",
        "smarterdx": "SmarterDx",
        "sifthealthcare": "Sift Healthcare",
    },
    "lever": {
        "veeva": "Veeva Systems",
    },
    "ashby": {},
}

# Companies to leave out, for example ["Company A", "Company B"].
ALREADY_APPLIED = []

# Your years of analytics experience.
MY_YEARS = 9

# Job titles you want, with points out of 25. The best match counts.
TITLES = {
    r"data scientist": 25,
    r"revenue (cycle|integrity|optimization).*(analyst|analytics)": 25,
    r"(health ?care|clinical|population health|claims).*(analyst|analytics)": 25,
    r"data (mining )?analyst": 23,
    r"(analyst|analytics).*(claims|reimbursement|payment integrity|revenue cycle)": 23,
    r"(reporting|business intelligence|bi|insights|informatics) analyst": 20,
    r"analytics": 16,
    r"analyst": 12,
}

# Titles to skip: more senior than you want, or a different field.
SKIP_TITLES = (
    r"\b(staff|principal|director|vp|vice president|head of|chief|manager|lead|intern|"
    r"internship|nurse|rn|physician|payroll|legal|grc|security|cybersecurity|recruiter|"
    r"logistics|software|sales)\b"
)

# Places you would work. US-remote jobs are always included.
PLACES = (
    r"new york|\bny\b|\bnyc\b|new jersey|\bnj\b|connecticut|\bct\b|maryland|\bmd\b|"
    r"baltimore|raleigh|charlotte|north carolina|\bnc\b"
)

# Skills to look for: name -> (search pattern, importance 1-3)
SKILLS = {
    "SQL": (r"\bsql\b", 3),
    "Python": (r"\bpython\b", 3),
    "R": (r"\bR\b(?!\s*&)", 2),
    "SAS": (r"\bsas\b", 1),
    "Excel": (r"\bexcel\b(?! (in|at)\b)", 1),
    "Tableau": (r"\btableau\b", 2),
    "Power BI": (r"\bpower ?bi\b", 2),
    "Looker": (r"\blooker\b", 1),
    "Snowflake": (r"\bsnowflake\b", 2),
    "dbt": (r"\bdbt\b", 1),
    "Cloud (AWS, Azure, GCP)": (r"\b(aws|azure|gcp|google cloud)\b", 1),
    "Epic": (r"\bEpic\b", 2),
    "Machine learning": (r"machine learning|predictive model|scikit|\bML\b", 3),
    "Statistics": (r"statistic|regression|hypothesis test", 2),
    "Dashboards": (r"dashboard|data visuali[sz]ation", 2),
    "Data pipelines": (r"\betl\b|\belt\b|pipeline", 1),
    "Revenue cycle": (r"revenue (cycle|integrity)|\brcm\b", 3),
    "Claims data": (r"\bclaims?\b", 3),
    "Billing": (r"\bbilling\b|\binvoic", 2),
    "Denials and appeals": (r"\bdenials?\b|\bappeals?\b", 2),
    "Reimbursement": (r"reimburse", 2),
    "Medicare / Medicaid": (r"medicare|medicaid|\bcms\b", 2),
    "Medical coding": (r"\bicd\b|icd-?10|\bcpt\b|\bhcpcs\b|\bdrg\b", 1),
    "Population health": (r"population health", 2),
    "EHR data": (r"\behr\b|\bemr\b|electronic health record", 1),
    "Quality assurance": (r"quality assurance|data quality|\bvalidat", 1),
    "Root cause analysis": (r"root[- ]cause", 1),
    "Reconciliation": (r"reconcil", 1),
    "Stakeholder communication": (r"stakeholder|cross-functional", 1),
}

# ----------------------------------------------------------------------------
# READING FILES AND JOB FEEDS
# ----------------------------------------------------------------------------


def read_document(path):
    """Return the text of a .pdf, .docx, .txt or .md file."""
    path = Path(path)
    if not path.exists():
        sys.exit(f"I can't find '{path}'. Put it in this folder or give the full path.")
    kind = path.suffix.lower()
    try:
        if kind == ".pdf":
            from pypdf import PdfReader
            text = "\n".join(page.extract_text() or "" for page in PdfReader(path).pages)
        elif kind == ".docx":
            from docx import Document
            doc = Document(path)
            parts = [p.text for p in doc.paragraphs]
            parts += [c.text for t in doc.tables for row in t.rows for c in row.cells]
            text = "\n".join(parts)
        elif kind in (".txt", ".md"):
            text = path.read_text(encoding="utf-8", errors="replace")
        else:
            sys.exit(f"'{path.name}' needs to be a .pdf, .docx or .txt file.")
    except ImportError:
        sys.exit("First run this:  pip install pypdf python-docx")
    if len(text.split()) < 20:
        sys.exit(f"'{path.name}' has almost no readable text. If it's a scan, "
                 "use the Word version or paste the text into a .txt file.")
    return text


def get_json(url):
    request = urllib.request.Request(url, headers={"User-Agent": "job-scout/1.0"})
    with urllib.request.urlopen(request, timeout=30) as response:
        return json.load(response)


def plain_text(markup):
    """Turn a job description's HTML into plain text."""
    text = html.unescape(html.unescape(markup or ""))
    return re.sub(r"\s+", " ", html.unescape(re.sub(r"<[^>]+>", " ", text))).strip()


def from_greenhouse(name):
    data = get_json(f"https://boards-api.greenhouse.io/v1/boards/{name}/jobs?content=true")
    for job in data["jobs"]:
        yield {
            "title": job["title"],
            "location": (job.get("location") or {}).get("name") or "",
            "url": job["absolute_url"],
            "text": plain_text(job.get("content")),
        }


def from_lever(name):
    for job in get_json(f"https://api.lever.co/v0/postings/{name}?mode=json"):
        where = job.get("categories") or {}
        places = where.get("allLocations") or [where.get("location") or ""]
        remote = "Remote" if job.get("workplaceType") == "remote" else ""
        sections = " ".join(s.get("content") or "" for s in job.get("lists") or [])
        yield {
            "title": job["text"],
            "location": "; ".join(p for p in [*places, remote, job.get("country")] if p),
            "url": job["hostedUrl"],
            "text": plain_text(" ".join([job.get("descriptionPlain") or "", sections,
                                         job.get("additionalPlain") or ""])),
        }


def from_ashby(name):
    for job in get_json(f"https://api.ashbyhq.com/posting-api/job-board/{name}")["jobs"]:
        remote = "Remote" if job.get("isRemote") else ""
        yield {
            "title": job["title"],
            "location": "; ".join(p for p in [job.get("location"), remote] if p),
            "url": job["jobUrl"],
            "text": plain_text(job.get("descriptionPlain")),
        }


FEEDS = {"greenhouse": from_greenhouse, "lever": from_lever, "ashby": from_ashby}

# ----------------------------------------------------------------------------
# SCORING: skills 55 + title 25 + experience 20 = 100
# ----------------------------------------------------------------------------


def find_skills(text):
    found = set()
    for skill, (pattern, _) in SKILLS.items():
        # "R" and "Epic" are matched with capitals only, so ordinary words don't count.
        flags = 0 if skill in ("R", "Epic") else re.IGNORECASE
        if re.search(pattern, text, flags):
            found.add(skill)
    return found


def years_required(text):
    """Highest minimum in phrases like '5+ years of' or '3-5 years of'."""
    pattern = (r"\b(\d{1,2})\s*(?:\+|(?:-|–|—|to)\s*\d{1,2}\+?)?\s*(?:years?|yrs?)['’]?\s+"
               r"(?:of|experience|working|in)\b")
    years = [int(y) for y in re.findall(pattern, text, re.IGNORECASE)]
    return max((y for y in years if y <= 15), default=0)


def location_ok(location):
    if re.search(PLACES, location, re.IGNORECASE):
        return True
    abroad = (r"india|canada|mexico|brazil|\buk\b|united kingdom|london|europe|emea|apac|"
              r"germany|france|spain|poland|serbia|philippines|australia|japan|china")
    if re.search(abroad, location, re.IGNORECASE):
        return False
    if re.search(r"remote", location, re.IGNORECASE):
        return True
    return location.strip().lower() in ("us", "usa", "united states", "")


def title_points(title):
    return max((points for pattern, points in TITLES.items()
                if re.search(pattern, title, re.IGNORECASE)), default=0)


def score_job(job, resume_skills):
    wanted = find_skills(job["title"] + " " + job["text"])
    matched, missing = wanted & resume_skills, wanted - resume_skills

    def weight(skills):
        return sum(SKILLS[s][1] for s in skills)

    # A posting that names very few skills can't earn full skill points.
    skill_part = 55 * weight(matched) / max(weight(wanted), 8)
    needed = years_required(job["text"])
    experience_part = max(0, 20 - 5 * max(0, needed - MY_YEARS))

    def ordered(skills):
        return sorted(skills, key=lambda s: (-SKILLS[s][1], s))

    return {
        **job,
        "score": round(skill_part + title_points(job["title"]) + experience_part),
        "matched": ordered(matched),
        "missing": ordered(missing),
        "years": needed,
    }


# ----------------------------------------------------------------------------
# RUNNING IT
# ----------------------------------------------------------------------------


def scout(resume_skills):
    results, skipped = [], []
    applied = [c.lower() for c in ALREADY_APPLIED]
    for system, boards in COMPANIES.items():
        for name, company in boards.items():
            if company.lower() in applied:
                continue
            try:
                jobs = list(FEEDS[system](name))
            except (urllib.error.URLError, TimeoutError, ValueError, KeyError) as error:
                print(f"  {company}: couldn't read the job feed ({error})")
                skipped.append(company)
                continue
            keep = [j for j in jobs
                    if title_points(j["title"])
                    and not re.search(SKIP_TITLES, j["title"], re.IGNORECASE)
                    and location_ok(j["location"])]
            print(f"  {company}: {len(jobs)} open, {len(keep)} worth scoring")
            results += [score_job({**j, "company": company}, resume_skills) for j in keep]
    results.sort(key=lambda j: -j["score"])
    return results, skipped


def safe_cell(value):
    """Stop spreadsheet apps from treating job text as a formula."""
    value = str(value)
    return "'" + value if value.startswith(("=", "+", "-", "@")) else value


def save_csv(results, path):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(["Score", "Company", "Title", "Location", "Years asked",
                         "Skills you match", "Not on your resume", "Link"])
        for j in results:
            writer.writerow([j["score"], *map(safe_cell, [
                j["company"], j["title"], j["location"], j["years"] or "not stated",
                ", ".join(j["matched"]), ", ".join(j["missing"]), j["url"]])])


def save_html(results, skipped, path):
    def e(value):
        return html.escape(str(value))

    cards = "".join(f"""
<article>
  <div class="score"><b>{j['score']}</b><i><span style="width:{min(j['score'], 100)}%"></span></i></div>
  <div>
    <h2><a href="{e(j['url']) if j['url'].startswith('https://') else '#'}">{e(j['title'])}</a></h2>
    <p>{e(j['company'])} · {e(j['location'] or 'Location not listed')} · {f"asks for {j['years']}+ years" if j['years'] else 'years not stated'}</p>
    <p><strong>You match:</strong> {e(', '.join(j['matched']) or 'none found')}</p>
    <p class="gap"><strong>Not on your resume:</strong> {e(', '.join(j['missing']) or 'nothing found')}</p>
  </div>
</article>""" for j in results) or "<p>No matching jobs today. Try adding companies.</p>"
    note = f"<p>Couldn't read: {e(', '.join(skipped))}.</p>" if skipped else ""
    today = datetime.now(timezone.utc).astimezone().strftime("%B %d, %Y")
    Path(path).write_text(f"""<!DOCTYPE html>
<html lang="en"><meta charset="utf-8"><meta name="viewport" content="width=device-width">
<title>Job matches</title>
<style>
body{{font:16px/1.5 system-ui,sans-serif;max-width:820px;margin:auto;padding:24px;background:#fdf7fc;color:#2e1a3b}}
h1{{color:#6b21a8;margin-bottom:0}} h2{{font-size:18px;margin:0}} a{{color:#7e22ce}} p{{margin:4px 0}}
article{{display:grid;grid-template-columns:84px 1fr;gap:20px;background:#fff;border:1px solid #ecd5f2;border-radius:10px;padding:18px;margin:14px 0}}
.score b{{font-size:30px;color:#be185d}} .score i{{display:block;height:8px;background:#f3e3f7;border-radius:4px}}
.score span{{display:block;height:8px;border-radius:4px;background:#db2777}} .gap{{color:#6b4a7a}}
</style>
<h1>Job matches</h1><p>{today} · {len(results)} jobs, best match first</p>{note}{cards}</html>""",
                          encoding="utf-8")


def main():
    parser = argparse.ArgumentParser(description="Find and score healthcare data jobs.")
    parser.add_argument("--resume", required=True, help="your resume (.pdf, .docx or .txt)")
    parser.add_argument("--job", help="score one saved posting instead of searching")
    args = parser.parse_args()

    resume_skills = find_skills(read_document(args.resume))
    print("Skills found on your resume:", ", ".join(sorted(resume_skills)) or "none")

    if args.job:
        text = read_document(args.job)
        title = next(line.strip() for line in text.splitlines() if line.strip())
        job = score_job({"title": title, "text": text}, resume_skills)
        print(f"\n{title}\nScore: {job['score']} out of 100")
        print("You match:", ", ".join(job["matched"]) or "none found")
        print("Not on your resume:", ", ".join(job["missing"]) or "nothing found")
        print("Years asked for:", job["years"] or "not stated")
        return

    print("\nChecking companies...")
    results, skipped = scout(resume_skills)
    if skipped and len(skipped) == sum(len(b) for b in COMPANIES.values()):
        sys.exit("\nNo company feed could be read. Check your internet connection.")
    save_csv(results, "job_matches.csv")
    save_html(results, skipped, "job_matches.html")
    print(f"\nFound {len(results)} jobs. Top matches:")
    for j in results[:10]:
        print(f"  {j['score']:>3}  {j['title']} at {j['company']} ({j['location']})")
    webbrowser.open(Path("job_matches.html").resolve().as_uri())


if __name__ == "__main__":
    main()
