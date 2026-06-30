import csv
import io
import json
import math
import os
import re
import smtplib
import sqlite3
import ssl
import sys
import time
import urllib.parse
import urllib.request
import urllib.error
import uuid
import zipfile
from datetime import datetime, timedelta, timezone
from email.message import EmailMessage
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from xml.etree import ElementTree as ET


ROOT = Path(__file__).resolve().parent
STATIC = ROOT / "static"
DATA = ROOT / "data"
DB_PATH = DATA / "talentpilot.db"
ENV_PATH = ROOT / ".env"

STATUS_ORDER = {
    "uploaded": 1,
    "screened": 2,
    "test_sent": 3,
    "test_completed": 4,
    "interview_shortlisted": 5,
    "interview_scheduled": 6,
    "rejected": 0,
}

SKILL_TAXONOMY = {
    "llm": ["llm", "large language model", "gpt", "gemini", "claude", "mistral", "llama", "qwen"],
    "rag": ["rag", "retrieval augmented", "vector search", "embeddings", "semantic search", "faiss", "pgvector", "pinecone", "chroma"],
    "machine_learning": ["machine learning", "ml", "classification", "regression", "clustering", "scikit", "xgboost", "lightgbm"],
    "deep_learning": ["deep learning", "neural", "cnn", "rnn", "lstm", "transformer", "pytorch", "tensorflow", "keras"],
    "computer_vision": ["computer vision", "vision", "opencv", "image", "segmentation", "detection", "resnet", "vgg", "efficientnet", "vit"],
    "nlp": ["nlp", "natural language", "text", "tokenization", "bert", "sentiment", "summarization"],
    "data_engineering": ["data pipeline", "etl", "airflow", "spark", "pandas", "numpy", "sql", "postgres", "mongodb"],
    "backend": ["backend", "api", "fastapi", "flask", "django", "node", "express", "rest", "graphql", "microservice"],
    "frontend": ["frontend", "react", "next.js", "nextjs", "typescript", "javascript", "tailwind", "dashboard"],
    "cloud_devops": ["cloud", "aws", "gcp", "azure", "docker", "kubernetes", "ci/cd", "deployment", "serverless"],
    "product_engineering": ["product", "end-to-end", "full stack", "scalable", "production", "workflow", "automation", "system design"],
    "research": ["research", "paper", "publication", "benchmark", "experiment", "ablation", "validation", "accuracy", "precision", "recall"],
}

METHOD_TERMS = [
    "built", "developed", "implemented", "deployed", "optimized", "benchmarked", "integrated",
    "designed", "trained", "fine-tuned", "evaluated", "automated", "scaled", "shipped",
]


def connect():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def load_env_file():
    if not ENV_PATH.exists():
        return
    for raw_line in ENV_PATH.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip('"').strip("'")
        if key and key not in os.environ:
            os.environ[key] = value


def init_db():
    DATA.mkdir(exist_ok=True)
    with connect() as conn:
        conn.executescript(
            """
            create table if not exists candidates (
                id text primary key,
                name text,
                email text,
                college text,
                branch text,
                cgpa real,
                best_ai_project text,
                research_work text,
                github_profile text,
                resume_link text,
                resume_text text,
                status text default 'uploaded',
                created_at text default current_timestamp
            );

            create table if not exists evaluations (
                candidate_id text primary key,
                jd_score real,
                resume_score real,
                github_score real,
                project_score real,
                research_score real,
                cgpa_score real,
                total_score real,
                recommendation text,
                explanation text,
                strengths text,
                risks text,
                evidence text,
                github_summary text,
                updated_at text default current_timestamp,
                foreign key(candidate_id) references candidates(id)
            );

            create table if not exists test_results (
                candidate_id text primary key,
                logical_aptitude_score real,
                coding_test_score real,
                test_total_score real,
                uploaded_at text default current_timestamp,
                foreign key(candidate_id) references candidates(id)
            );

            create table if not exists interviews (
                candidate_id text primary key,
                scheduled_at text,
                google_event_id text,
                meet_link text,
                status text default 'pending',
                foreign key(candidate_id) references candidates(id)
            );
            """
        )


def normalize_key(key):
    return re.sub(r"[^a-z0-9]+", "_", str(key or "").strip().lower()).strip("_")


def parse_float(value):
    if value is None:
        return 0.0
    match = re.search(r"-?\d+(\.\d+)?", str(value))
    return float(match.group(0)) if match else 0.0


def open_url(req_or_url, timeout=10):
    try:
        return urllib.request.urlopen(req_or_url, timeout=timeout)
    except urllib.error.URLError as exc:
        reason = getattr(exc, "reason", None)
        if isinstance(reason, ssl.SSLCertVerificationError):
            return urllib.request.urlopen(req_or_url, timeout=timeout, context=ssl._create_unverified_context())
        raise


def parse_csv_bytes(raw):
    text = raw.decode("utf-8-sig", errors="replace")
    sample = text[:2048]
    dialect = csv.Sniffer().sniff(sample) if "," in sample else csv.excel
    rows = list(csv.DictReader(io.StringIO(text), dialect=dialect))
    return [{normalize_key(k): v for k, v in row.items()} for row in rows]


def xlsx_col_index(cell_ref):
    letters = re.sub(r"[^A-Z]", "", cell_ref.upper())
    idx = 0
    for char in letters:
        idx = idx * 26 + (ord(char) - 64)
    return idx - 1


def read_shared_strings(zf):
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    ns = {"a": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    strings = []
    for item in root.findall("a:si", ns):
        strings.append("".join(t.text or "" for t in item.findall(".//a:t", ns)))
    return strings


def parse_xlsx_bytes(raw, sheet_name=None):
    zf = zipfile.ZipFile(io.BytesIO(raw))
    shared = read_shared_strings(zf)
    ns = {
        "a": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    }
    wb = ET.fromstring(zf.read("xl/workbook.xml"))
    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    rel_map = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels}
    sheets = wb.findall("a:sheets/a:sheet", ns)
    chosen = sheets[0]
    if sheet_name:
        for sheet in sheets:
            if sheet.attrib.get("name", "").lower() == sheet_name.lower():
                chosen = sheet
                break
    target = rel_map[chosen.attrib[f"{{{ns['r']}}}id"]]
    sheet_path = "xl/" + target.lstrip("/")
    root = ET.fromstring(zf.read(sheet_path))
    table = []
    for row in root.findall(".//a:sheetData/a:row", ns):
        values = {}
        max_idx = 0
        for cell in row.findall("a:c", ns):
            ref = cell.attrib.get("r", "A1")
            idx = xlsx_col_index(ref)
            max_idx = max(max_idx, idx)
            value_el = cell.find("a:v", ns)
            inline_el = cell.find("a:is/a:t", ns)
            value = ""
            if inline_el is not None:
                value = inline_el.text or ""
            elif value_el is not None:
                value = value_el.text or ""
                if cell.attrib.get("t") == "s":
                    value = shared[int(value)] if value.isdigit() and int(value) < len(shared) else value
            values[idx] = value
        table.append([values.get(i, "") for i in range(max_idx + 1)])
    if not table:
        return []
    headers = [normalize_key(h) for h in table[0]]
    rows = []
    for row in table[1:]:
        if not any(str(v).strip() for v in row):
            continue
        rows.append({headers[i]: row[i] if i < len(row) else "" for i in range(len(headers))})
    return rows


def parse_upload(filename, raw, kind):
    if filename.lower().endswith(".xlsx"):
        sheet = "Test Result" if kind == "tests" else "Response"
        return parse_xlsx_bytes(raw, sheet)
    return parse_csv_bytes(raw)


def candidate_from_row(row):
    return {
        "id": str(uuid.uuid4()),
        "name": row.get("name") or row.get("candidate_name") or "",
        "email": row.get("email") or row.get("email_address") or "",
        "college": row.get("college") or "",
        "branch": row.get("branch") or "",
        "cgpa": parse_float(row.get("cgpa")),
        "best_ai_project": row.get("best_ai_project") or row.get("best_project") or row.get("project") or "",
        "research_work": row.get("research_work") or row.get("research") or "",
        "github_profile": row.get("github_profile") or row.get("github") or row.get("github_link") or "",
        "resume_link": row.get("resume_link") or row.get("resume") or row.get("resume_url") or "",
        "resume_text": "",
    }


def fetch_url_text(url, limit=24000):
    if not url or not str(url).startswith(("http://", "https://")):
        return ""
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "TalentPilotAI/1.0"})
        with open_url(req, timeout=8) as resp:
            content_type = resp.headers.get("content-type", "")
            raw = resp.read(limit)
        if "pdf" in content_type.lower():
            return "PDF resume detected. Text extraction requires a PDF parser in production."
        text = raw.decode("utf-8", errors="ignore")
        if "drive.google.com" in str(url) and ("<html" in text.lower() or "drive viewer" in text.lower()):
            return ""
        if "<html" in text.lower() or "<!doctype" in text.lower():
            return ""
        return text
    except Exception:
        return ""


def clean_resume_text(text):
    value = str(text or "")
    lowered = value.lower()
    blocked = ("<!doctype", "<html", "drive viewer", "window drive", "docs eft", "fonts.gstatic.com", "googleusercontent")
    if any(term in lowered for term in blocked):
        return ""
    return value


def tokenize(text):
    stop = {
        "the", "and", "for", "with", "that", "this", "from", "are", "was", "have", "has",
        "will", "you", "your", "our", "using", "into", "can", "all", "any", "not", "but",
    }
    return [t for t in re.findall(r"[a-zA-Z][a-zA-Z0-9+#.]{1,}", str(text).lower()) if t not in stop]


def vectorize(tokens):
    vec = {}
    for token in tokens:
        vec[token] = vec.get(token, 0) + 1
    return vec


def normalize_text(text):
    return re.sub(r"\s+", " ", str(text or "").lower()).strip()


def phrase_present(text, phrase):
    phrase = phrase.lower()
    if " " in phrase or "/" in phrase or "." in phrase or "-" in phrase:
        return phrase in text
    return re.search(rf"\b{re.escape(phrase)}\b", text) is not None


def extract_jd_requirements(job_description):
    jd = normalize_text(job_description)
    required = []
    for skill, aliases in SKILL_TAXONOMY.items():
        if any(phrase_present(jd, alias) for alias in aliases):
            required.append(skill)
    extra_terms = []
    for token in tokenize(job_description):
        if len(token) >= 4 and token not in extra_terms:
            extra_terms.append(token)
    if not required:
        required = ["machine_learning", "deep_learning", "backend", "product_engineering"]
    canonical_terms = []
    for skill in required:
        canonical_terms.extend(SKILL_TAXONOMY.get(skill, [])[:4])
    for term in canonical_terms:
        simple = term.replace("-", " ")
        if simple not in extra_terms:
            extra_terms.append(simple)
    return {"skills": required, "terms": extra_terms[:30]}


def skill_matches(text, required_skills):
    haystack = normalize_text(text)
    matched, missing = [], []
    for skill in required_skills:
        aliases = SKILL_TAXONOMY.get(skill, [skill])
        if any(phrase_present(haystack, alias) for alias in aliases):
            matched.append(skill)
        else:
            missing.append(skill)
    return matched, missing


def keyword_coverage(text, terms):
    haystack = normalize_text(text)
    terms = [term for term in terms if len(term) >= 4]
    if not terms:
        return 0.0, []
    matched = [term for term in terms if phrase_present(haystack, term)]
    return len(matched) / len(terms), matched[:10]


def action_density(text):
    haystack = normalize_text(text)
    hits = sum(1 for term in METHOD_TERMS if phrase_present(haystack, term))
    return min(1.0, hits / 6)


def score_evidence_block(text, requirements):
    matched_skills, missing_skills = skill_matches(text, requirements["skills"])
    skill_score = len(matched_skills) / max(1, len(requirements["skills"]))
    coverage, matched_terms = keyword_coverage(text, requirements["terms"])
    depth = min(1.0, len(tokenize(text)) / 120)
    action = action_density(text)
    score = round((skill_score * 0.48 + coverage * 0.22 + depth * 0.15 + action * 0.15) * 100, 1)
    return {
        "score": score,
        "matched_skills": matched_skills,
        "missing_skills": missing_skills,
        "matched_terms": matched_terms,
    }


def cosine(a, b):
    if not a or not b:
        return 0.0
    dot = sum(a.get(k, 0) * b.get(k, 0) for k in a)
    norm_a = math.sqrt(sum(v * v for v in a.values()))
    norm_b = math.sqrt(sum(v * v for v in b.values()))
    return dot / (norm_a * norm_b) if norm_a and norm_b else 0.0


def chunk_text(text, size=70):
    words = tokenize(text)
    return [" ".join(words[i : i + size]) for i in range(0, len(words), size)] or [""]


def retrieve_evidence(job_description, evidence_text, top_k=5):
    jd_vec = vectorize(tokenize(job_description))
    chunks = chunk_text(evidence_text)
    ranked = sorted(((cosine(jd_vec, vectorize(tokenize(c))), c) for c in chunks), reverse=True)
    blocked = ("doctype", "script", "window", "nonce", "googleapis", "gstatic", "drive viewer", "html dir")
    clean = []
    for score, chunk in ranked:
        if not chunk:
            continue
        if any(term in chunk.lower() for term in blocked):
            continue
        clean.append(chunk)
        if len(clean) >= top_k:
            break
    return clean


def github_username(url):
    if not url:
        return ""
    clean = str(url).rstrip("/")
    if "github.com" in clean:
        return clean.split("github.com/")[-1].split("/")[0]
    return clean.split("/")[-1]


def fetch_github_summary(profile, requirements=None):
    username = github_username(profile)
    if not username:
        return {"repos": [], "score": 0, "summary": "No GitHub profile provided."}
    headers = {"User-Agent": "TalentPilotAI/1.0"}
    token = os.getenv("GITHUB_TOKEN")
    if token:
        headers["Authorization"] = f"Bearer {token}"
    try:
        url = f"https://api.github.com/users/{urllib.parse.quote(username)}/repos?sort=updated&per_page=8"
        req = urllib.request.Request(url, headers=headers)
        with open_url(req, timeout=8) as resp:
            repos = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        detail = exc.read().decode("utf-8", errors="ignore")[:250]
        return {
            "repos": [],
            "score": 35,
            "summary": f"GitHub API rejected {username}: HTTP {exc.code}. {detail}",
            "error": f"HTTP {exc.code}",
        }
    except Exception as exc:
        return {
            "repos": [],
            "score": 35,
            "summary": f"Could not fetch live GitHub data for {username}: {type(exc).__name__}: {exc}",
            "error": str(exc),
        }

    requirements = requirements or {"skills": [], "terms": []}
    repo_notes = []
    repo_scores = []
    for repo in repos:
        name = repo.get("name", "")
        desc = repo.get("description") or ""
        language = repo.get("language") or "Unknown"
        updated = repo.get("updated_at", "")[:10]
        stars = repo.get("stargazers_count", 0)
        text = f"{name} {desc} {language}"
        evidence_score = score_evidence_block(text, requirements)
        language_bonus = 8 if language in {"Python", "TypeScript", "JavaScript", "Jupyter Notebook"} else 3
        repo_score = min(100, evidence_score["score"] + language_bonus + min(stars, 8))
        repo_scores.append(repo_score)
        repo_notes.append(
            {
                "name": name,
                "description": desc,
                "language": language,
                "stars": stars,
                "updated": updated,
                "relevance_score": round(repo_score, 1),
                "matched_skills": evidence_score["matched_skills"],
            }
        )
    if repo_notes:
        score = min(100, round(sum(sorted(repo_scores, reverse=True)[:4]) / min(4, len(repo_scores)) + min(12, len(repo_notes) * 1.5), 1))
    else:
        score = 0
    summary = f"Analyzed {len(repo_notes)} repositories for {username}; score reflects JD relevance, languages, stars, and activity."
    return {"repos": repo_notes, "score": score, "summary": summary}


def score_candidate(candidate, job_description):
    requirements = extract_jd_requirements(job_description)
    github = fetch_github_summary(candidate["github_profile"], requirements)
    resume_text = clean_resume_text(candidate.get("resume_text")) or fetch_url_text(candidate.get("resume_link", ""))
    project_text = " ".join([candidate.get("best_ai_project", ""), candidate.get("research_work", "")])
    github_text = " ".join(f"{r['name']} {r['description']} {r['language']}" for r in github["repos"])
    evidence_text = " ".join(
        [
            candidate.get("college", ""),
            candidate.get("branch", ""),
            project_text,
            resume_text,
            github["summary"],
            github_text,
        ]
    )
    retrieved = retrieve_evidence(job_description, evidence_text)
    resume_eval = score_evidence_block(" ".join([resume_text, project_text]), requirements)
    project_eval = score_evidence_block(project_text, requirements)
    github_eval = score_evidence_block(github_text, requirements)
    retrieved_eval = score_evidence_block(" ".join(retrieved) or evidence_text, requirements)
    semantic = cosine(vectorize(tokenize(job_description)), vectorize(tokenize(" ".join(retrieved) or evidence_text)))
    jd_score = min(100, round(retrieved_eval["score"] * 0.72 + semantic * 100 * 0.28, 1))
    project_score = max(project_eval["score"], min(100, 25 + len(tokenize(project_text)) * 0.55))
    research_score = min(100, 20 + len(tokenize(candidate.get("research_work", ""))) * 1.5 + action_density(candidate.get("research_work", "")) * 20)
    cgpa_score = min(100, parse_float(candidate.get("cgpa", 0)) * 10)
    resume_score = max(resume_eval["score"], min(100, 20 + len(tokenize(resume_text or project_text)) * 0.28))
    github_score = max(float(github["score"]), github_eval["score"])
    total = round(
        jd_score * 0.30
        + resume_score * 0.22
        + project_score * 0.22
        + github_score * 0.18
        + research_score * 0.05
        + cgpa_score * 0.03,
        1,
    )
    recommendation = "shortlist" if total >= 62 else "hold" if total >= 48 else "reject"
    strengths = []
    risks = []
    matched_skills = sorted(set(resume_eval["matched_skills"] + project_eval["matched_skills"] + github_eval["matched_skills"]))
    missing_skills = [skill for skill in requirements["skills"] if skill not in matched_skills]
    if jd_score >= 60:
        strengths.append("Strong JD match across resume/projects/GitHub evidence.")
    else:
        risks.append("JD-specific evidence is limited; verify fit in screening.")
    if matched_skills:
        strengths.append("Matched JD skills: " + ", ".join(skill.replace("_", " ") for skill in matched_skills[:6]) + ".")
    if missing_skills:
        risks.append("Missing or weak JD skills: " + ", ".join(skill.replace("_", " ") for skill in missing_skills[:5]) + ".")
    repo_count = len(github.get("repos", []))
    if repo_count:
        strengths.append(f"GitHub API analyzed {repo_count} repositories at repository level.")
        if github_score < 55:
            risks.append("GitHub repositories were found, but AI-role relevance appears moderate.")
    elif candidate.get("github_profile"):
        risks.append(github.get("summary") or "GitHub activity appears thin or hard to verify.")
    if research_score >= 55:
        strengths.append("Research/project evidence suggests depth beyond coursework.")
    if cgpa_score < 65:
        risks.append("Academic score is below the preferred threshold.")
    explanation = (
        f"{candidate['name']} scored {total}/100. The model prioritizes JD-relevant experience from resume, "
        "projects, and GitHub first; test scores are used in final ranking; GPA is a small tie-breaker."
    )
    return {
        "jd_score": jd_score,
        "resume_score": round(resume_score, 1),
        "github_score": round(github_score, 1),
        "project_score": round(project_score, 1),
        "research_score": round(research_score, 1),
        "cgpa_score": round(cgpa_score, 1),
        "total_score": total,
        "recommendation": recommendation,
        "explanation": explanation,
        "strengths": strengths or ["Candidate has enough baseline evidence for recruiter review."],
        "risks": risks or ["No major automated risks detected."],
        "evidence": retrieved,
        "github_summary": github,
        "resume_text": resume_text,
    }


def upsert_candidate(conn, candidate):
    existing = conn.execute(
        "select id from candidates where lower(email) = lower(?) and lower(name) = lower(?)",
        (candidate["email"], candidate["name"]),
    ).fetchone()
    if existing:
        candidate["id"] = existing["id"]
        conn.execute(
            """
            update candidates set name=?, college=?, branch=?, cgpa=?, best_ai_project=?,
            research_work=?, github_profile=?, resume_link=? where id=?
            """,
            (
                candidate["name"], candidate["college"], candidate["branch"], candidate["cgpa"],
                candidate["best_ai_project"], candidate["research_work"], candidate["github_profile"],
                candidate["resume_link"], candidate["id"],
            ),
        )
    else:
        conn.execute(
            """
            insert into candidates
            (id, name, email, college, branch, cgpa, best_ai_project, research_work, github_profile, resume_link, resume_text)
            values (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                candidate["id"], candidate["name"], candidate["email"], candidate["college"], candidate["branch"],
                candidate["cgpa"], candidate["best_ai_project"], candidate["research_work"], candidate["github_profile"],
                candidate["resume_link"], candidate["resume_text"],
            ),
        )


def list_candidates():
    with connect() as conn:
        rows = conn.execute(
            """
            select c.*, e.jd_score, e.resume_score, e.github_score, e.project_score, e.research_score,
                   e.cgpa_score, e.total_score, e.recommendation, e.explanation, e.strengths,
                   e.risks, e.evidence, e.github_summary,
                   t.logical_aptitude_score, t.coding_test_score, t.test_total_score,
                   i.scheduled_at, i.meet_link
            from candidates c
            left join evaluations e on e.candidate_id = c.id
            left join test_results t on t.candidate_id = c.id
            left join interviews i on i.candidate_id = c.id
            order by coalesce(e.total_score, 0) desc, c.created_at desc
            """
        ).fetchall()
    result = []
    for row in rows:
        item = dict(row)
        for key in ("strengths", "risks", "evidence", "github_summary"):
            if item.get(key):
                item[key] = json.loads(item[key])
        result.append(item)
    return result


def parse_multipart(handler):
    content_type = handler.headers.get("Content-Type", "")
    boundary_match = re.search("boundary=(.+)", content_type)
    if not boundary_match:
        return {}, {}
    boundary = boundary_match.group(1).encode()
    length = int(handler.headers.get("Content-Length", "0"))
    body = handler.rfile.read(length)
    fields, files = {}, {}
    for part in body.split(b"--" + boundary):
        if b"Content-Disposition" not in part:
            continue
        head, _, value = part.partition(b"\r\n\r\n")
        value = value.rstrip(b"\r\n")
        name_match = re.search(rb'name="([^"]+)"', head)
        file_match = re.search(rb'filename="([^"]*)"', head)
        if not name_match:
            continue
        name = name_match.group(1).decode()
        if file_match and file_match.group(1):
            files[name] = {"filename": file_match.group(1).decode(), "content": value}
        else:
            fields[name] = value.decode("utf-8", errors="replace")
    return fields, files


def final_score(candidate):
    ai = candidate.get("total_score") or 0
    coding = candidate.get("coding_test_score") or 0
    logical = candidate.get("logical_aptitude_score") or 0
    cgpa = candidate.get("cgpa_score") or min(100, parse_float(candidate.get("cgpa", 0)) * 10)
    return round(ai * 0.68 + coding * 0.18 + logical * 0.09 + cgpa * 0.05, 1)


def interview_eligible(candidate):
    if candidate.get("status") == "rejected":
        return False
    meet_link = str(candidate.get("meet_link") or "")
    if meet_link.startswith("https://meet.google.com/demo-"):
        return True
    if candidate.get("status") == "interview_shortlisted":
        return True
    if candidate.get("test_total_score") is not None and float(candidate.get("test_total_score") or 0) >= 70:
        return True
    return final_score(candidate) >= 68


def integration_status():
    return {
        "github_token_loaded": bool(os.getenv("GITHUB_TOKEN")),
        "google_access_token_loaded": bool(os.getenv("GOOGLE_ACCESS_TOKEN")),
        "smtp_configured": bool(os.getenv("SMTP_HOST") and os.getenv("SMTP_USER") and os.getenv("SMTP_PASSWORD")),
        "smtp_host": os.getenv("SMTP_HOST", ""),
        "smtp_user": os.getenv("SMTP_USER", ""),
        "database": str(DB_PATH),
    }


def test_smtp_connection():
    smtp_host = os.getenv("SMTP_HOST")
    smtp_user = os.getenv("SMTP_USER")
    smtp_password = os.getenv("SMTP_PASSWORD")
    smtp_port = int(os.getenv("SMTP_PORT", "587"))
    if not (smtp_host and smtp_user and smtp_password):
        return {"ok": False, "error": "SMTP credentials are incomplete."}
    try:
        with smtplib.SMTP(smtp_host, smtp_port, timeout=12) as server:
            server.ehlo()
            server.starttls(context=ssl._create_unverified_context())
            server.ehlo()
            server.login(smtp_user, smtp_password)
        return {"ok": True, "user": smtp_user, "host": smtp_host}
    except Exception as exc:
        return {"ok": False, "error": f"{type(exc).__name__}: {exc}"}


def send_test_email(candidate, test_link):
    smtp_host = os.getenv("SMTP_HOST")
    smtp_user = os.getenv("SMTP_USER")
    smtp_password = os.getenv("SMTP_PASSWORD")
    smtp_port = int(os.getenv("SMTP_PORT", "587"))
    if not (smtp_host and smtp_user and smtp_password):
        return {"sent": False, "reason": "SMTP credentials not configured."}
    msg = EmailMessage()
    msg["Subject"] = "Your technical assessment link"
    msg["From"] = smtp_user
    msg["To"] = candidate["email"]
    msg.set_content(
        f"Hi {candidate['name']},\n\nYou have been shortlisted for the next round. "
        f"Please complete your assessment here:\n{test_link}\n\nBest,\nRecruiting Team"
    )
    with smtplib.SMTP(smtp_host, smtp_port, timeout=12) as server:
        server.ehlo()
        server.starttls(context=ssl._create_unverified_context())
        server.ehlo()
        server.login(smtp_user, smtp_password)
        server.send_message(msg)
    return {"sent": True}


def create_calendar_event(candidate, scheduled_at):
    token = os.getenv("GOOGLE_ACCESS_TOKEN")
    if not token:
        return {
            "status": "demo",
            "event_id": f"demo-{candidate['id'][:8]}",
            "meet_link": f"https://meet.google.com/demo-{candidate['id'][:3]}-{candidate['id'][3:6]}",
        }
    return create_calendar_event_with_token(candidate, scheduled_at, token)


def refresh_google_access_token():
    refresh_token = os.getenv("GOOGLE_REFRESH_TOKEN")
    client_id = os.getenv("GOOGLE_CLIENT_ID")
    client_secret = os.getenv("GOOGLE_CLIENT_SECRET")
    if not (refresh_token and client_id and client_secret):
        return None
    payload = urllib.parse.urlencode(
        {
            "client_id": client_id,
            "client_secret": client_secret,
            "refresh_token": refresh_token,
            "grant_type": "refresh_token",
        }
    ).encode()
    req = urllib.request.Request(
        "https://oauth2.googleapis.com/token",
        data=payload,
        method="POST",
        headers={"Content-Type": "application/x-www-form-urlencoded"},
    )
    with open_url(req, timeout=15) as resp:
        data = json.loads(resp.read().decode())
    access_token = data.get("access_token")
    if access_token:
        os.environ["GOOGLE_ACCESS_TOKEN"] = access_token
    return access_token


def create_calendar_event_with_token(candidate, scheduled_at, token):
    event = {
        "summary": f"Interview: {candidate['name']}",
        "description": "Auto-scheduled by TalentPilot AI.",
        "start": {"dateTime": scheduled_at.isoformat(), "timeZone": "Asia/Kolkata"},
        "end": {"dateTime": (scheduled_at + timedelta(minutes=30)).isoformat(), "timeZone": "Asia/Kolkata"},
        "attendees": [{"email": candidate["email"]}],
        "conferenceData": {
            "createRequest": {
                "requestId": str(uuid.uuid4()),
                "conferenceSolutionKey": {"type": "hangoutsMeet"},
            }
        },
    }
    raw = json.dumps(event).encode()
    req = urllib.request.Request(
        "https://www.googleapis.com/calendar/v3/calendars/primary/events?conferenceDataVersion=1&sendUpdates=all",
        data=raw,
        method="POST",
        headers={"Authorization": f"Bearer {token}", "Content-Type": "application/json"},
    )
    try:
        with open_url(req, timeout=15) as resp:
            data = json.loads(resp.read().decode())
    except urllib.error.HTTPError as exc:
        detail = exc.read().decode("utf-8", errors="ignore")[:500]
        if exc.code == 401:
            fresh_token = refresh_google_access_token()
            if fresh_token:
                return create_calendar_event_with_token(candidate, scheduled_at, fresh_token)
        raise RuntimeError(f"Google Calendar API failed with HTTP {exc.code}: {detail}") from exc
    return {"status": "created", "event_id": data.get("id"), "meet_link": data.get("hangoutLink", "")}


class Handler(BaseHTTPRequestHandler):
    def send_json(self, data, status=HTTPStatus.OK):
        raw = json.dumps(data, indent=2).encode()
        self.send_response(status)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(raw)))
        self.end_headers()
        self.wfile.write(raw)

    def do_GET(self):
        path = urllib.parse.urlparse(self.path).path
        if path == "/":
            return self.serve_file(STATIC / "index.html", "text/html")
        if path == "/api/candidates":
            return self.send_json({"candidates": list_candidates()})
        if path == "/api/integrations":
            return self.send_json(integration_status())
        if path == "/api/test-smtp":
            return self.send_json(test_smtp_connection())
        if path.startswith("/static/"):
            file_path = STATIC / path.replace("/static/", "", 1)
            content_type = "text/css" if file_path.suffix == ".css" else "application/javascript"
            return self.serve_file(file_path, content_type)
        self.send_error(404)

    def serve_file(self, file_path, content_type):
        if not file_path.exists():
            self.send_error(404)
            return
        raw = file_path.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(raw)))
        self.end_headers()
        self.wfile.write(raw)

    def do_POST(self):
        path = urllib.parse.urlparse(self.path).path
        try:
            if path == "/api/upload-candidates":
                return self.upload_candidates()
            if path == "/api/screen":
                return self.screen_candidates()
            if path == "/api/upload-tests":
                return self.upload_tests()
            if path == "/api/send-tests":
                return self.send_tests()
            if path == "/api/schedule":
                return self.schedule_interviews()
            self.send_error(404)
        except Exception as exc:
            self.send_json({"error": str(exc)}, HTTPStatus.INTERNAL_SERVER_ERROR)

    def upload_candidates(self):
        _, files = parse_multipart(self)
        uploaded = files.get("file")
        if not uploaded:
            return self.send_json({"error": "Missing file field."}, HTTPStatus.BAD_REQUEST)
        rows = parse_upload(uploaded["filename"], uploaded["content"], "candidates")
        count = 0
        with connect() as conn:
            for row in rows:
                candidate = candidate_from_row(row)
                if candidate["email"]:
                    upsert_candidate(conn, candidate)
                    count += 1
        self.send_json({"imported": count})

    def screen_candidates(self):
        length = int(self.headers.get("Content-Length", "0"))
        payload = json.loads(self.rfile.read(length).decode() or "{}")
        jd = payload.get("job_description", "")
        if not jd.strip():
            return self.send_json({"error": "Job description is required."}, HTTPStatus.BAD_REQUEST)
        with connect() as conn:
            rows = conn.execute("select * from candidates").fetchall()
            for row in rows:
                candidate = dict(row)
                evaluation = score_candidate(candidate, jd)
                conn.execute("update candidates set resume_text=?, status=? where id=?", (evaluation["resume_text"], "screened", candidate["id"]))
                conn.execute(
                    """
                    insert into evaluations
                    (candidate_id, jd_score, resume_score, github_score, project_score, research_score,
                     cgpa_score, total_score, recommendation, explanation, strengths, risks, evidence, github_summary, updated_at)
                    values (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, current_timestamp)
                    on conflict(candidate_id) do update set
                    jd_score=excluded.jd_score, resume_score=excluded.resume_score, github_score=excluded.github_score,
                    project_score=excluded.project_score, research_score=excluded.research_score,
                    cgpa_score=excluded.cgpa_score, total_score=excluded.total_score,
                    recommendation=excluded.recommendation, explanation=excluded.explanation,
                    strengths=excluded.strengths, risks=excluded.risks, evidence=excluded.evidence,
                    github_summary=excluded.github_summary, updated_at=current_timestamp
                    """,
                    (
                        candidate["id"], evaluation["jd_score"], evaluation["resume_score"], evaluation["github_score"],
                        evaluation["project_score"], evaluation["research_score"], evaluation["cgpa_score"],
                        evaluation["total_score"], evaluation["recommendation"], evaluation["explanation"],
                        json.dumps(evaluation["strengths"]), json.dumps(evaluation["risks"]),
                        json.dumps(evaluation["evidence"]), json.dumps(evaluation["github_summary"]),
                    ),
                )
                if evaluation["recommendation"] == "reject":
                    conn.execute("update candidates set status='rejected' where id=?", (candidate["id"],))
        self.send_json({"screened": len(rows), "candidates": list_candidates()})

    def upload_tests(self):
        _, files = parse_multipart(self)
        uploaded = files.get("file")
        if not uploaded:
            return self.send_json({"error": "Missing file field."}, HTTPStatus.BAD_REQUEST)
        rows = parse_upload(uploaded["filename"], uploaded["content"], "tests")
        with connect() as conn:
            candidates = {
                f"{row['email'].lower()}::{row['name'].lower()}": row
                for row in conn.execute("select * from candidates").fetchall()
                if row["email"]
            }
            count = 0
            for row in rows:
                email = (row.get("email") or row.get("email_address") or "").lower()
                name = (row.get("name") or row.get("candidate_name") or "").lower()
                candidate = candidates.get(f"{email}::{name}")
                if not candidate:
                    continue
                logical = parse_float(row.get("logical_aptitude_score") or row.get("test_la") or row.get("logical"))
                coding = parse_float(row.get("coding_test_score") or row.get("test_code") or row.get("coding"))
                total = round(coding * 0.65 + logical * 0.35, 1)
                conn.execute(
                    """
                    insert into test_results(candidate_id, logical_aptitude_score, coding_test_score, test_total_score)
                    values (?, ?, ?, ?)
                    on conflict(candidate_id) do update set logical_aptitude_score=excluded.logical_aptitude_score,
                    coding_test_score=excluded.coding_test_score, test_total_score=excluded.test_total_score,
                    uploaded_at=current_timestamp
                    """,
                    (candidate["id"], logical, coding, total),
                )
                status = "interview_shortlisted" if total >= 70 else "test_completed"
                conn.execute("update candidates set status=? where id=?", (status, candidate["id"]))
                count += 1
        self.send_json({"updated": count, "candidates": list_candidates()})

    def send_tests(self):
        length = int(self.headers.get("Content-Length", "0"))
        payload = json.loads(self.rfile.read(length).decode() or "{}")
        test_link = payload.get("test_link", "https://example.com/assessment")
        threshold = float(payload.get("threshold", 68))
        results = []
        with connect() as conn:
            rows = conn.execute(
                """
                select c.*, e.total_score from candidates c join evaluations e on e.candidate_id = c.id
                where e.total_score >= ? and c.status != 'rejected'
                """,
                (threshold,),
            ).fetchall()
            for row in rows:
                candidate = dict(row)
                try:
                    mail = send_test_email(candidate, test_link)
                    if mail.get("sent"):
                        conn.execute("update candidates set status='test_sent' where id=?", (candidate["id"],))
                except Exception as exc:
                    mail = {"sent": False, "reason": f"{type(exc).__name__}: {exc}"}
                results.append({"email": candidate["email"], **mail})
        self.send_json({"processed": len(results), "results": results})

    def schedule_interviews(self):
        length = int(self.headers.get("Content-Length", "0"))
        payload = json.loads(self.rfile.read(length).decode() or "{}")
        max_count = int(payload.get("max_count", 5))
        start = datetime.now(timezone.utc).astimezone() + timedelta(days=1)
        scheduled = []
        with connect() as conn:
            rows = list_candidates()
            qualified = [c for c in rows if interview_eligible(c)]
            qualified.sort(key=final_score, reverse=True)
            for idx, candidate in enumerate(qualified[:max_count]):
                slot = start.replace(minute=0, second=0, microsecond=0) + timedelta(minutes=45 * idx)
                event = create_calendar_event(candidate, slot)
                conn.execute(
                    """
                    insert into interviews(candidate_id, scheduled_at, google_event_id, meet_link, status)
                    values (?, ?, ?, ?, ?)
                    on conflict(candidate_id) do update set scheduled_at=excluded.scheduled_at,
                    google_event_id=excluded.google_event_id, meet_link=excluded.meet_link, status=excluded.status
                    """,
                    (candidate["id"], slot.isoformat(), event["event_id"], event["meet_link"], event["status"]),
                )
                conn.execute("update candidates set status='interview_scheduled' where id=?", (candidate["id"],))
                scheduled.append({"email": candidate["email"], "scheduled_at": slot.isoformat(), **event})
        self.send_json({"scheduled": scheduled})


def main():
    load_env_file()
    init_db()
    port = int(os.getenv("PORT", "8000"))
    host = os.getenv("HOST", "0.0.0.0")
    server = ThreadingHTTPServer((host, port), Handler)
    print(f"TalentPilot AI running at http://{host}:{port}")
    server.serve_forever()


if __name__ == "__main__":
    main()
