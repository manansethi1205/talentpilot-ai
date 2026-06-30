# Architecture Document

## Objective

TalentPilot AI automates the early recruitment workflow for AI engineering roles. It ingests candidate data, evaluates each candidate against a job description, analyzes GitHub repositories, ranks candidates, sends assessment links, processes test results, and schedules interviews.

## System Components

1. **Recruiter Dashboard**
   - Uploads candidate datasets and test results.
   - Accepts the job description.
   - Displays ranked candidates, evidence, risks, and status.

2. **Application Backend**
   - Python HTTP server.
   - SQLite persistence.
   - CSV/XLSX parser.
   - Screening, scoring, email, and scheduling endpoints.

3. **Candidate Database**
   - `candidates`: profile, resume, GitHub, pipeline status.
   - `evaluations`: AI score breakdown and explanation.
   - `test_results`: aptitude and coding scores.
   - `interviews`: scheduled slot, event id, Meet link.

4. **Evidence Collection**
   - Structured CSV/XLSX fields.
   - Resume link text where retrievable.
   - GitHub repository metadata using the GitHub REST API.

5. **AI Evaluation Layer**
   - Builds a candidate evidence document.
   - Uses a lightweight RAG-style retrieval step:
     - Tokenize job description.
     - Chunk candidate evidence.
     - Rank chunks by cosine similarity.
     - Score using only the strongest evidence.
   - Produces explainable score components instead of a black-box rank.

6. **Automation Layer**
   - SMTP email for test invitations.
   - Google Calendar REST API for interview events and Google Meet links.

## Pipeline

```txt
uploaded
  -> screened
  -> test_sent
  -> test_completed
  -> interview_shortlisted
  -> interview_scheduled
```

Candidates can also move to:

```txt
rejected
```

## Scoring Method

Pre-test AI screening score:

```txt
30% JD-specific evidence relevance
22% resume/relevant experience
22% project depth and implementation evidence
18% GitHub repository-level relevance
5% research depth
3% CGPA
```

Post-test score:

```txt
68% AI screening score
18% coding test score
9% logical aptitude score
5% CGPA
```

The scoring layer extracts required skills from the job description using a skill taxonomy across LLMs, RAG, ML, deep learning, computer vision, NLP, backend, frontend, cloud, data engineering, research, and product engineering. Candidate resume/project/GitHub evidence is scored against those JD-derived requirements rather than a fixed short keyword list.

## GitHub Repository Evaluation

The GitHub analyzer fetches recent public repositories and evaluates:

- Repository names and descriptions.
- Primary language.
- Stars.
- Updated date.
- Relevance to skills explicitly requested in the job description.
- Number of relevant repositories.

This satisfies the repository-level analysis requirement and gives recruiters a concrete reason for the GitHub score.

## Google Calendar Integration

When `GOOGLE_ACCESS_TOKEN` is configured, the scheduler creates Calendar events using:

```txt
POST https://www.googleapis.com/calendar/v3/calendars/primary/events?conferenceDataVersion=1&sendUpdates=all
```

The event payload includes `conferenceData.createRequest`, which asks Google Calendar to generate a Google Meet link.

For local demos without credentials, the app creates demo event IDs and demo Meet-style links while preserving the same database workflow.

## Scalability Considerations

- Replace SQLite with Postgres/Supabase for production.
- Move GitHub and resume processing to a background worker.
- Store resume files in object storage.
- Use pgvector/Supabase Vector for real embedding retrieval.
- Add OAuth for multiple recruiters.
- Add audit logs for every automated decision.
- Add retry queues for email and calendar failures.

## Suggested Production Upgrade

The current implementation is optimized for a 3-4 hour assignment build. A production version should use:

- Next.js or FastAPI frontend/backend.
- Supabase Postgres and Storage.
- A queue such as Celery, BullMQ, or Cloud Tasks.
- OpenAI, Gemini, or an open-source model served through vLLM/Ollama.
- Vector search for resumes, README files, and project descriptions.
- Full Google OAuth consent flow.
