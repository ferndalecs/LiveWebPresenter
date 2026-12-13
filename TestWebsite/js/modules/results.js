// Records each check's outcome on its card and in window.__liveWebResults (read by the integration tests).
const results = {};
window.__liveWebResults = results;

export function report(name, status, detail = "") {
  results[name] = { status, detail };
  const card = document.querySelector(`[data-check="${name}"]`);
  if (card) {
    card.dataset.status = status;
    card.title = detail;
  }
  updateSummary();
}

function updateSummary() {
  const values = Object.values(results);
  const pass = values.filter(r => r.status === "pass").length;
  const fail = values.filter(r => r.status === "fail").length;
  const manual = values.filter(r => r.status === "manual").length;
  const el = document.getElementById("summary");
  if (el) el.textContent = `${pass} passed, ${fail} failed, ${manual} to try by hand.`;
  window.__liveWebSummary = { pass, fail, manual, total: values.length };
}

/** Runs a check with a timeout; a check resolves to [status, detail]. */
export async function check(name, fn, timeoutMs = 8000) {
  try {
    const timeout = new Promise((_, reject) => setTimeout(() => reject(new Error("timed out")), timeoutMs));
    const [status, detail] = await Promise.race([fn(), timeout]);
    report(name, status, detail);
  } catch (e) {
    report(name, "fail", String(e && e.message || e));
  }
}
