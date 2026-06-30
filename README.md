# TalentPilot AI

AI-powered candidate screening platform for the Visl AI Labs assignment.

## Hosted Application

https://talentpilot-ai-z51s.onrender.com

## Features

- Upload candidate datasets as CSV or XLSX.
- Paste a job description and run explainable JD-driven screening.
- Extract evidence from candidate fields, resume/project text, and GitHub repositories.
- Analyze GitHub at repository level using repo names, descriptions, languages, stars, recency, and JD relevance.
- Rank candidates with a transparent scoring rubric that prioritizes JD-relevant resume, project, and GitHub evidence before test scores and GPA.
- Send test links through recruiter-owned SMTP credentials.
- Upload test results and automatically progress candidates.
- Schedule interviews with real Google Calendar events and Google Meet links when OAuth credentials are configured.

## Quick Start

```bash
python app.py
```

Open:

```txt
http://127.0.0.1:8000
```

The app uses only the Python standard library and stores data in:

```txt
data/talentpilot.db
```

## Optional Environment Variables

```bash
GITHUB_TOKEN=...
SMTP_HOST=smtp.gmail.com
SMTP_PORT=587
SMTP_USER=your-email@gmail.com
SMTP_PASSWORD=your-app-password
GOOGLE_ACCESS_TOKEN=...
GOOGLE_REFRESH_TOKEN=...
GOOGLE_CLIENT_ID=...
GOOGLE_CLIENT_SECRET=...
PORT=8000
```

`GOOGLE_ACCESS_TOKEN` must have Google Calendar event creation permission. When present, the app calls Google Calendar's events API with `conferenceDataVersion=1` to request a Google Meet link. `GOOGLE_REFRESH_TOKEN`, `GOOGLE_CLIENT_ID`, and `GOOGLE_CLIENT_SECRET` allow the app to refresh expired access tokens.

## Dataset Format

Candidate dataset fields:

- Name
- Email
- College
- Branch
- CGPA
- Best AI Project
- Research Work
- GitHub Profile
- Resume Link

Test result fields:

- Email
- Logical Aptitude Score / test la
- Coding Test Score / test code
