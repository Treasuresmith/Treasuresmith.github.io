# Job Scout

A Python script that finds open data and analytics roles at healthcare companies and scores each one against your resume.

## What it does

1. Reads each company's public job feed (Greenhouse, Lever or Ashby).
2. Keeps roles that match your job titles and locations.
3. Scores each role out of 100 and lists the skills it asks for that your resume doesn't mention.
4. Saves the results as a web page and a spreadsheet.

It needs no login, and it never applies to jobs or sends messages. Your resume stays on your computer.

## How the score works

| Part | Points | Based on |
|---|---|---|
| Skills | 55 | Share of the posting's skills found on your resume, with core skills such as SQL and claims data counting more |
| Job title | 25 | How closely the title matches the roles you want |
| Experience | 20 | Years the posting asks for compared with yours |

The score is keyword-based. Use it to decide what to read first, not whether you qualify.

## Use it

```
pip install -r requirements.txt
python job_scout.py --resume my_resume.pdf
```

To score one saved posting:

```
python job_scout.py --resume my_resume.pdf --job posting.txt
```

Results are saved as `job_matches.html` and `job_matches.csv`. To change the companies, titles, locations, skills or years of experience, edit the settings at the top of `job_scout.py`.
