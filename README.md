# TalentPilot AI

AI-powered candidate screening platform for the Visl AI Labs assignment.

## Features

- Upload candidate datasets as CSV or XLSX.
- Paste a job description and run explainable AI-style screening.
- Extract evidence from candidate fields, resume links, and GitHub repositories.
- Rank candidates with a transparent scoring rubric.
- Send test links through recruiter-owned SMTP credentials.
- Upload test results and automatically progress candidates.
- Schedule interviews with Google Calendar/Meet when an access token is configured.
- Fall back to demo Meet links when calendar credentials are not configured.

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
PORT=8000
```

`GOOGLE_ACCESS_TOKEN` must have Google Calendar event creation permission. When present, the app calls Google Calendar's events API with `conferenceDataVersion=1` to request a Google Meet link.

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

