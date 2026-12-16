const $ = (id) => document.getElementById(id);
const files = { current: null, prior: null };
let maxMb = 25;
let polling = null;
const reviews = {};   // job id -> {loading}, {findings} or {error}
const drafts = {};    // "jobId/findingId" -> comment being typed (kept across the 60s refresh)

const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));

async function api(path, opts = {}) {
  const r = await fetch(path, { credentials: "same-origin", ...opts });
  if (r.status === 401) { location.href = "/"; throw new Error("logged out"); }
  const body = r.headers.get("content-type")?.includes("json") ? await r.json() : null;
  if (!r.ok) throw new Error(body?.detail || `Error ${r.status}`);
  return body;
}

function setFile(kind, f) {
  if (f && !/\.pdf$/i.test(f.name)) { message("bad", `${f.name} is not a PDF.`); return; }
  if (f && f.size > maxMb * 1024 * 1024) { message("bad", `Files must be under ${maxMb} MB.`); return; }
  files[kind] = f || null;
  $(`name-${kind}`).textContent = f ? `${f.name} (${(f.size / 1048576).toFixed(1)} MB)` : "";
  $(`drop-${kind}`).classList.toggle("has", !!f);
  $("run").disabled = !files.current;
  $("clear").hidden = !files.current && !files.prior;
  message();
}

function message(kind, text) {
  $("upload-msg").innerHTML = text ? `<div class="note ${kind}">${esc(text)}</div>` : "";
}

for (const kind of ["current", "prior"]) {
  const drop = $(`drop-${kind}`), input = $(kind);
  input.addEventListener("change", () => setFile(kind, input.files[0]));
  drop.addEventListener("dragover", (e) => { e.preventDefault(); drop.classList.add("over"); });
  drop.addEventListener("dragleave", () => drop.classList.remove("over"));
  drop.addEventListener("drop", (e) => { e.preventDefault(); drop.classList.remove("over"); setFile(kind, e.dataTransfer.files[0]); });
}

$("clear").onclick = () => { $("current").value = ""; $("prior").value = ""; setFile("current"); setFile("prior"); };

$("run").onclick = async () => {
  const fd = new FormData();
  fd.append("current", files.current);
  if (files.prior) fd.append("prior", files.prior);
  $("run").disabled = true;
  message("info", "Uploading...");
  try {
    await api("/api/jobs", { method: "POST", body: fd });
    $("clear").click();
    message();
    refresh();
  } catch (e) {
    message("bad", e.message);
    $("run").disabled = !files.current;
  }
};

function metric(label, value, cls = "") { return `<div class="metric ${cls}"><b>${value}</b><span class="muted small">${label}</span></div>`; }

let modalJob = null;
const shownModal = new Set();

function parsePages(text, max) {
  const out = new Set();
  for (const part of text.split(",")) {
    const m = part.trim().match(/^(\d+)\s*(?:[-–to]+\s*(\d+))?$/);
    if (!m) { if (part.trim()) return null; continue; }
    const a = +m[1], b = m[2] ? +m[2] : a;
    if (a < 1 || b > max || b < a) return null;
    for (let p = a; p <= b; p++) out.add(p);
  }
  return out;
}

function openModal(j) {
  modalJob = j;
  shownModal.add(j.id);
  $("modal-file").textContent = `${j.name} - ${j.pages} pages`;
  $("modal-err").hidden = true;
  const kindName = { fs: "Financial statements", report: "Auditor's report", scan: "Scanned - read with OCR",
                     front: "Not part of the financial statements", legend: "From an earlier TieOut run" };
  $("modal-sections").innerHTML = j.sections.map((s, i) => {
    const pr = s.pages[0] === s.pages[1] ? `${s.pages[0]}` : `${s.pages[0]}-${s.pages[1]}`;
    return `<label class="sec ${s.check ? "" : "off"}" data-i="${i}">
      <input type="checkbox" ${s.check ? "checked" : ""} ${s.kind === "legend" ? "disabled" : ""}>
      <span class="sec-name">${esc(s.label)}<span class="sec-kind">${kindName[s.kind] || ""}</span></span>
      <input class="pr" type="text" inputmode="numeric" value="${pr}" aria-label="Pages">
    </label>`;
  }).join("");
  document.querySelectorAll("#modal-sections .sec input[type=checkbox]").forEach((c) =>
    c.addEventListener("change", () => c.closest(".sec").classList.toggle("off", !c.checked)));
  $("modal").hidden = false;
}

$("modal-go").onclick = async () => {
  const pages = new Set();
  for (const row of document.querySelectorAll("#modal-sections .sec")) {
    if (!row.querySelector("input[type=checkbox]").checked) continue;
    const got = parsePages(row.querySelector(".pr").value, modalJob.pages);
    if (!got) {
      $("modal-err").textContent = `Pages for "${row.querySelector(".sec-name").firstChild.textContent}" should look like 5-12 or 5-8, 10 (1 to ${modalJob.pages}).`;
      $("modal-err").hidden = false;
      return;
    }
    got.forEach((p) => pages.add(p));
  }
  if (!pages.size) { $("modal-err").textContent = "Tick at least one part to check."; $("modal-err").hidden = false; return; }
  try {
    await api(`/api/jobs/${modalJob.id}/start`, { method: "POST", headers: { "Content-Type": "application/json" },
                                                 body: JSON.stringify({ pages: [...pages] }) });
    $("modal").hidden = true;
    refresh();
  } catch (e) { $("modal-err").textContent = e.message; $("modal-err").hidden = false; }
};

$("modal-cancel").onclick = async () => {
  $("modal").hidden = true;
  try { await api(`/api/jobs/${modalJob.id}`, { method: "DELETE" }); } catch (e) { /* already gone */ }
  refresh();
};

const progress = (j) => (j.stage_total ? `page ${j.stage_done ?? 0} of ${j.stage_total}` : "");

function renderJob(j) {
  const head = `<div class="job-head"><span class="job-name">${esc(j.name)}</span>
    <span class="muted small">${j.prior_name ? "with prior year: " + esc(j.prior_name) : "no prior-year file"}</span></div>`;
  if (j.status === "reading")
    return `<div class="job">${head}<p><span class="spinner"></span>Reading the PDF... ${progress(j)} ${j.elapsed ?? 0}s
      <span class="muted small">(scanned and print-to-PDF copies take longer)</span></p>
      <div class="actions"><button class="link" data-del="${j.id}">Cancel</button></div></div>`;
  if (j.status === "choose")
    return `<div class="job">${head}<p>Choose which parts of the PDF to check.</p>
      <div class="actions"><button class="primary" data-choose="${j.id}">Choose parts</button>
      <button class="link" data-del="${j.id}">Remove</button></div></div>`;
  if (j.status === "queued")
    return `<div class="job">${head}<p><span class="spinner"></span>Waiting - number ${j.position} in the queue.</p>
      <div class="actions"><button class="link" data-del="${j.id}">Cancel</button></div></div>`;
  if (j.status === "running")
    return `<div class="job">${head}<p><span class="spinner"></span>${j.stage === "checks" ? "Checking every figure..." : "Reading the pages..."} ${progress(j)} ${j.elapsed ?? 0}s
      <span class="muted small">(scanned pages take longer)</span></p>
      <div class="actions"><button class="link" data-del="${j.id}">Cancel</button></div></div>`;
  if (j.status === "cancelling")
    return `<div class="job">${head}<p><span class="spinner"></span>Cancelling... the file is removed as soon as the current page finishes.</p></div>`;
  if (j.status === "failed")
    return `<div class="job">${head}<div class="note bad">${esc(j.error)}</div>
      <button class="link" data-del="${j.id}">Remove</button></div>`;
  if (j.status !== "done")   // a page left open from an earlier version of the app: never leave the user staring at nothing
    return `<div class="job">${head}<p><span class="spinner"></span>Working... ${j.elapsed ?? 0}s
      <span class="muted small">(if this does not move, reload the page)</span></p></div>`;

  const notes = [];
  if (j.warning) notes.push(`<div class="note warn">${esc(j.warning)}</div>`);
  if (j.exceptions === 0 && j.checks > 0) notes.push(`<div class="note ok">No exceptions found. Review any amber items, then spot-check the tickmarked PDF.</div>`);
  if (j.ocr_pages?.length) notes.push(`<div class="note info">${j.ocr_pages.length} scanned page(s) were read with OCR (pages ${j.ocr_pages.join(", ")}). Exceptions on these pages may be misread figures - confirm them against the PDF.</div>`);
  if (j.was_marked) notes.push(`<div class="note warn">This PDF was already tickmarked by an earlier run. Upload the original PDF for a clean copy.</div>`);

  const byCheck = (j.by_check || []).map((c) => `<tr><td><span class="code">${esc(c.code)}</span></td><td>${esc(c.check)}</td>
    <td class="num">${c.agree}</td><td class="num">${c.exceptions}</td><td class="num">${c.review}</td></tr>`).join("");
  const items = (j.items || []).map((r) => `<tr><td><span class="pill ${r.status}">${r.status}</span></td><td class="num">${r.page}</td>
    <td>${esc(r.check)}</td><td>${esc(r.where)}</td><td>${esc(r.line)}</td><td>${esc(r.column)}</td>
    <td class="num">${esc(r.shown)}</td><td class="num">${esc(r.expected)}</td><td>${esc(r.comment)}</td></tr>`).join("");

  return `<div class="job">${head}
    <div class="metrics">${metric("Checks run", j.checks ?? 0)}${metric("Agree", j.agree ?? 0, "ok")}
      ${metric("Exceptions", j.exceptions ?? 0, j.exceptions ? "bad" : "")}${metric("To review", j.review ?? 0, j.review ? "warn" : "")}</div>
    ${notes.join("")}
    <div class="actions">
      <a class="btn primary" href="/api/jobs/${j.id}/pdf">Tickmarked PDF</a>
      <a class="btn" href="/api/jobs/${j.id}/xlsx">Excel report</a>
      <button class="link" data-del="${j.id}">Delete now</button>
    </div>
    <div class="review"><h2>Review</h2><div data-rev="${j.id}">${reviewHTML(j.id)}</div></div>
    <p class="muted small">${j.pages ?? 0} pages, ${j.seconds ?? 0}s.${j.left_out ? ` Pages left out: ${esc(j.left_out)}.` : ""} Deleted automatically in ${j.expires_in} min.</p>
    <details><summary>Checks by type</summary><div class="table"><table>
      <thead><tr><th>Code</th><th>Check</th><th>Agree</th><th>Exceptions</th><th>Review</th></tr></thead><tbody>${byCheck}</tbody></table></div></details>
    ${items ? `<details ${j.exceptions ? "open" : ""}><summary>Exceptions and items to review (${j.items.length})</summary><div class="table"><table>
      <thead><tr><th>Status</th><th>Page</th><th>Check</th><th>Where</th><th>Line</th><th>Column</th><th>Shown</th><th>Expected</th><th>Comment</th></tr></thead>
      <tbody>${items}</tbody></table></div></details>` : ""}
  </div>`;
}

const decisionText = { none: "No decision yet", accept: "Accepted", discrepancy: "Marked as discrepancy", open: "Left open" };

function reviewItem(jid, f) {
  const key = `${jid}/${f.id}`;
  const dec = f.decision || "none";
  const status = f.status === "exception" ? "Exception" : "Review";
  const comment = key in drafts ? drafts[key] : (f.comment || "");
  const btn = (value, text) => `<button class="${dec === value ? "primary" : ""}" data-job="${esc(jid)}" data-fid="${esc(f.id)}" data-dec="${value}">${text}</button>`;
  return `<div class="finding">
    <div class="finding-head"><span class="pill ${status}">${status}</span><b>${esc(f.line)}</b>
      <span class="muted small">page ${f.page}${f.column ? ` - ${esc(f.column)}` : ""}${f.check ? ` - ${esc(f.check)}` : ""}</span></div>
    <div class="finding-figs"><span class="muted small">Shown</span><b>${esc(f.shown)}</b>
      <span class="muted small">Expected</span><b>${esc(f.expected)}</b></div>
    ${f.message ? `<div class="muted small">${esc(f.message)}</div>` : ""}
    <div class="actions finding-actions">${btn("accept", "Accept")}${btn("discrepancy", "Mark as discrepancy")}${btn("open", "Leave open")}
      <span class="pill dec-${dec}">${decisionText[dec] || decisionText.none}</span></div>
    ${f.decided_by && dec !== "none" ? `<div class="muted small">Saved by ${esc(f.decided_by)} on ${esc(f.decided_date)} ${esc(f.decided_time)}</div>` : ""}
    <textarea data-job="${esc(jid)}" data-fid="${esc(f.id)}" rows="2" placeholder="Comment (optional)">${esc(comment)}</textarea>
  </div>`;
}

function reviewHTML(jid) {
  const rv = reviews[jid];
  if (!rv || rv.loading) return `<p class="muted small"><span class="spinner"></span>Loading review items...</p>`;
  if (rv.error) return `<div class="note bad">${esc(rv.error)}</div>`;
  const items = (rv.findings || []).filter((f) => f.status !== "agree");
  if (!items.length) return `<p class="muted">No exceptions or items to review.</p>`;
  const pages = [...new Set(items.map((f) => f.page))].sort((a, b) => a - b);
  return pages.map((p) => {
    const rows = items.filter((f) => f.page === p);
    return `<div class="review-page"><div class="review-page-head">
      <h3>Page ${p} <span class="muted small">(${rows.length} item${rows.length > 1 ? "s" : ""})</span></h3>
      <button class="link" data-acceptall="${p}" data-job="${esc(jid)}">Accept all on this page</button></div>
      ${rows.map((f) => reviewItem(jid, f)).join("")}</div>`;
  }).join("");
}

function showReview(jid) {
  const box = document.querySelector(`[data-rev="${jid}"]`);
  if (box) box.innerHTML = reviewHTML(jid);
}

async function loadReview(jid) {
  try {
    const findings = await api(`/api/jobs/${jid}/findings`);
    reviews[jid] = { findings };
    for (const f of findings) { const k = `${jid}/${f.id}`; if (!(k in drafts)) drafts[k] = f.comment || ""; }
  } catch (e) {
    if (e.message === "logged out") return;
    reviews[jid] = { error: e.message };
  }
  showReview(jid);
}

function mergeSaved(f, rec) {
  Object.assign(f, { decision: rec.decision, comment: rec.comment, decided_by: rec.reviewer,
                     decided_date: rec.date, decided_time: rec.time });
}

async function saveDecision(jid, fid, decision) {
  const f = reviews[jid]?.findings?.find((x) => x.id === fid);
  if (!f) return;
  const key = `${jid}/${fid}`;
  const comment = key in drafts ? drafts[key] : (f.comment || "");
  try {
    const rec = await api(`/api/jobs/${encodeURIComponent(jid)}/findings/${encodeURIComponent(fid)}`, {
      method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ decision, comment }),
    });
    mergeSaved(f, rec);
    drafts[key] = rec.comment;
  } catch (e) {
    if (e.message !== "logged out") alert(e.message);
  }
}

async function acceptPage(jid, page) {   // a finding already marked as a discrepancy is never overwritten
  const skip = ["accept", "discrepancy"];
  for (const f of (reviews[jid]?.findings || []).filter((x) => x.status !== "agree" && x.page === page
       && !skip.includes(x.decision || "none")))
    await saveDecision(jid, f.id, "accept");
  showReview(jid);
}

async function saveComment(jid, fid, text) {
  const f = reviews[jid]?.findings?.find((x) => x.id === fid);
  if (!f || (f.comment || "") === text) return;      // nothing new to save
  try {
    const rec = await api(`/api/jobs/${encodeURIComponent(jid)}/findings/${encodeURIComponent(fid)}`, {
      method: "POST", headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ decision: f.decision || "none", comment: text }),
    });
    mergeSaved(f, rec);
    drafts[`${jid}/${fid}`] = rec.comment;
  } catch (e) {
    if (e.message !== "logged out") alert(e.message);
  }
}

$("jobs").addEventListener("click", (e) => {
  const b = e.target.closest("[data-dec]");
  if (b) { saveDecision(b.dataset.job, b.dataset.fid, b.dataset.dec).then(() => showReview(b.dataset.job)); return; }
  const all = e.target.closest("[data-acceptall]");
  if (all) acceptPage(all.dataset.job, +all.dataset.acceptall);
});
$("jobs").addEventListener("input", (e) => {
  const t = e.target.closest("textarea[data-fid]");
  if (t) drafts[`${t.dataset.job}/${t.dataset.fid}`] = t.value;
});
$("jobs").addEventListener("change", (e) => {
  const t = e.target.closest("textarea[data-fid]");
  if (t) saveComment(t.dataset.job, t.dataset.fid, t.value);
});

async function refresh() {
  let busy = true;
  try {
    const jobs = await api("/api/jobs");
    // never wipe a comment box the reviewer is typing in: leave the page alone and poll again
    if (document.activeElement?.matches?.("#jobs textarea")) {
      busy = jobs.some((j) => ["reading", "queued", "running", "cancelling"].includes(j.status));
      return;
    }
    const openState = {};
    document.querySelectorAll("#jobs details").forEach((d, i) => (openState[i] = d.open));
    $("jobs-card").hidden = !jobs.length;
    for (const id of Object.keys(reviews)) if (!jobs.some((j) => j.id === id)) delete reviews[id];
    const load = jobs.filter((j) => j.status === "done" && !reviews[j.id]);
    load.forEach((j) => { reviews[j.id] = { loading: true }; });
    $("jobs").innerHTML = jobs.map(renderJob).join("");
    document.querySelectorAll("#jobs details").forEach((d, i) => { if (i in openState) d.open = openState[i]; });
    load.forEach((j) => loadReview(j.id));
    document.querySelectorAll("[data-del]").forEach((b) => (b.onclick = async () => {
      try { await api(`/api/jobs/${b.dataset.del}`, { method: "DELETE" }); } catch (e) { alert(e.message); }
      refresh();
    }));
    document.querySelectorAll("[data-choose]").forEach((b) => (b.onclick = () =>
      openModal(jobs.find((x) => x.id === b.dataset.choose))));
    const fresh = jobs.find((x) => x.status === "choose" && !shownModal.has(x.id));
    if (fresh && $("modal").hidden) openModal(fresh);
    busy = jobs.some((j) => ["reading", "queued", "running", "cancelling"].includes(j.status));
  } catch (e) {
    if (e.message !== "logged out") message("bad", `Could not load the results: ${e.message}`);
  } finally {
    clearTimeout(polling);
    polling = setTimeout(refresh, busy ? 2000 : 60000);  // never leave the page frozen: keep polling even after an error
  }
}

(async () => {
  try {
    const me = await api("/api/me");
    maxMb = me.max_mb;
    $("who").textContent = `Logged in as ${me.user}`;
    $("keep").textContent = me.keep_minutes;
    const checks = await api("/api/checks");
    $("legend").querySelector("tbody").innerHTML = checks.map((c) =>
      `<tr><td><span class="code">${esc(c.code)}</span></td><td>${esc(c.name)}</td><td>${esc(c.meaning)}</td></tr>`).join("");
  } catch (e) {
    if (e.message !== "logged out") message("bad", e.message);
  }
  refresh();   // show any results already waiting, even if the legend above failed to load
})();
