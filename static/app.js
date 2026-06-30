let candidates = [];

const $ = (id) => document.getElementById(id);

function toast(message) {
  const box = $("toast");
  box.textContent = message;
  box.classList.add("show");
  setTimeout(() => box.classList.remove("show"), 3200);
}

async function api(path, options = {}) {
  const response = await fetch(path, options);
  const data = await response.json();
  if (!response.ok) throw new Error(data.error || "Request failed");
  return data;
}

function pct(value) {
  return `${Math.max(0, Math.min(100, Number(value || 0)))}%`;
}

function statusClass(status) {
  if (["interview_shortlisted", "interview_scheduled", "test_sent"].includes(status)) return "good";
  if (status === "rejected") return "bad";
  return "warn";
}

function finalScore(candidate) {
  const ai = Number(candidate.total_score || 0);
  const coding = Number(candidate.coding_test_score || 0);
  const logical = Number(candidate.logical_aptitude_score || 0);
  return Math.round((ai * 0.6 + coding * 0.25 + logical * 0.15) * 10) / 10;
}

function renderMetrics() {
  $("mTotal").textContent = candidates.length;
  $("mScreened").textContent = candidates.filter((c) => c.total_score !== null && c.total_score !== undefined).length;
  $("mTests").textContent = candidates.filter((c) => c.test_total_score !== null && c.test_total_score !== undefined).length;
  $("mInterviews").textContent = candidates.filter((c) => c.status === "interview_scheduled").length;
}

function renderRows() {
  const filter = $("statusFilter").value;
  const rows = candidates.filter((c) => !filter || c.status === filter);
  $("candidateRows").innerHTML = rows
    .map((candidate) => {
      const test = candidate.test_total_score ? `${candidate.test_total_score}/100` : "Pending";
      const decision = candidate.recommendation || "not screened";
      return `
        <tr>
          <td>
            <div class="candidate">
              <strong>${candidate.name || "Unnamed"}</strong>
              <small>${candidate.email || ""}</small>
              <small>${candidate.college || ""} ${candidate.branch ? `· ${candidate.branch}` : ""}</small>
            </div>
          </td>
          <td>
            <div class="score">
              <strong>${candidate.total_score ?? "—"}</strong>
              <div class="bar"><span style="--value:${pct(candidate.total_score)}"></span></div>
            </div>
          </td>
          <td>
            <div class="score">
              <strong>${candidate.github_score ?? "—"}</strong>
              <div class="bar"><span style="--value:${pct(candidate.github_score)}"></span></div>
            </div>
          </td>
          <td>${test}</td>
          <td><span class="pill ${statusClass(candidate.status)}">${(candidate.status || "uploaded").replaceAll("_", " ")}</span></td>
          <td>
            <span class="pill ${decision === "shortlist" ? "good" : decision === "reject" ? "bad" : "warn"}">${decision}</span>
            <br />
            <button class="link-btn" onclick="openDetail('${candidate.id}')">View reasoning</button>
          </td>
        </tr>
      `;
    })
    .join("");
}

function render() {
  renderMetrics();
  renderRows();
}

async function loadCandidates() {
  const data = await api("/api/candidates");
  candidates = data.candidates;
  render();
}

function list(items) {
  return `<ul>${(items || []).map((item) => `<li>${item}</li>`).join("")}</ul>`;
}

function openDetail(id) {
  const candidate = candidates.find((c) => c.id === id);
  if (!candidate) return;
  $("detailName").textContent = candidate.name || "Candidate";
  const repos = candidate.github_summary?.repos || [];
  $("detailBody").innerHTML = `
    <div class="detail-grid">
      <div class="detail-box">
        <h3>Explainable Scores</h3>
        <p>Final post-test score: <strong>${finalScore(candidate)}</strong></p>
        <p>JD ${candidate.jd_score ?? "—"} · Resume ${candidate.resume_score ?? "—"} · GitHub ${candidate.github_score ?? "—"} · Project ${candidate.project_score ?? "—"} · Research ${candidate.research_score ?? "—"} · CGPA ${candidate.cgpa_score ?? "—"}</p>
      </div>
      <div class="detail-box">
        <h3>AI Decision</h3>
        <p>${candidate.explanation || "Run screening to generate an AI explanation."}</p>
      </div>
      <div class="detail-box">
        <h3>Strengths</h3>
        ${list(candidate.strengths)}
      </div>
      <div class="detail-box">
        <h3>Risks</h3>
        ${list(candidate.risks)}
      </div>
      <div class="detail-box">
        <h3>Retrieved Evidence</h3>
        ${list(candidate.evidence)}
      </div>
      <div class="detail-box">
        <h3>GitHub Repositories</h3>
        ${repos.length ? list(repos.map((r) => `${r.name} · ${r.language} · relevance ${r.relevance_score ?? "—"} · ${r.stars} stars · ${r.updated}`)) : "<p>No repository data available.</p>"}
      </div>
    </div>
  `;
  $("detailDialog").showModal();
}

window.openDetail = openDetail;

$("candidateForm").addEventListener("submit", async (event) => {
  event.preventDefault();
  const form = new FormData(event.currentTarget);
  const data = await api("/api/upload-candidates", { method: "POST", body: form });
  toast(`Imported ${data.imported} candidates`);
  await loadCandidates();
});

$("screenForm").addEventListener("submit", async (event) => {
  event.preventDefault();
  toast("Screening candidates. GitHub calls may take a moment...");
  const data = await api("/api/screen", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ job_description: $("jobDescription").value }),
  });
  candidates = data.candidates;
  toast(`Screened ${data.screened} candidates`);
  render();
});

$("emailForm").addEventListener("submit", async (event) => {
  event.preventDefault();
  const data = await api("/api/send-tests", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ test_link: $("testLink").value, threshold: $("threshold").value }),
  });
  toast(`Processed ${data.processed} shortlisted candidates`);
  await loadCandidates();
});

$("testForm").addEventListener("submit", async (event) => {
  event.preventDefault();
  const form = new FormData(event.currentTarget);
  const data = await api("/api/upload-tests", { method: "POST", body: form });
  toast(`Updated ${data.updated} test results`);
  candidates = data.candidates;
  render();
});

$("scheduleForm").addEventListener("submit", async (event) => {
  event.preventDefault();
  try {
    const data = await api("/api/schedule", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ max_count: $("maxCount").value }),
    });
    toast(`Scheduled ${data.scheduled.length} interviews`);
    await loadCandidates();
  } catch (error) {
    toast(error.message);
  }
});

$("refreshBtn").addEventListener("click", loadCandidates);
$("statusFilter").addEventListener("change", renderRows);
$("closeDialog").addEventListener("click", () => $("detailDialog").close());

loadCandidates().catch((error) => toast(error.message));
