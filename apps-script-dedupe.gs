// Paste into Google Sheet > Extensions > Apps Script. Deploy as Web app (Execute as: Me, Access: Anyone).
// Updated: server-side email dedupe + email validation added in doPost().
const CATS = ["Product and code", "Process and flow", "People and knowledge"];
const WS = [
  ["Extra features", "Building the wrong feature or product", "Over-engineering", "Defects", "AI-generated code waste"],
  ["Partially done work", "Handoffs", "Delays", "Management activities", "Backlog mismanagement"],
  ["Relearning", "Task switching", "Cognitive load", "Psychological distress", "Ineffective communication"]];
const RI = {3: 0.58, 5: 1.12};
const hdr = (g, a, b) => g + ": " + a + " vs " + b;
const GROUPS = [{g: "Level 1", items: CATS}].concat(CATS.map((c, i) => ({g: c, items: WS[i]})));

// Sheet value: positive = left item more important (1 = equal), negative = right item more important.
const toA = v => v > 0 ? v : 1 / -v;

function ahp(A) {
  const n = A.length, mul = w => A.map(r => r.reduce((s, a, j) => s + a * w[j], 0));
  let w = Array(n).fill(1 / n);
  for (let k = 0; k < 100; k++) { const x = mul(w), t = x.reduce((a, b) => a + b, 0); w = x.map(v => v / t); }
  const lam = mul(w).reduce((s, v, i) => s + v / w[i], 0) / n;
  return {w: w, CR: n > 2 ? ((lam - n) / (n - 1)) / RI[n] : 0};
}

function matrix(items, get) { // get(a,b) returns a_ij for i<j
  const n = items.length, A = items.map(() => Array(n).fill(1));
  for (let i = 0; i < n; i++) for (let j = i + 1; j < n; j++) { A[i][j] = get(items[i], items[j]); A[j][i] = 1 / A[i][j]; }
  return A;
}

function analyse(headers, rows) {
  const idx = {}; headers.forEach((h, i) => idx[h] = i);
  const resp = [];
  rows.forEach((r, n) => {
    const crs = []; let ok = true;
    GROUPS.forEach(G => {
      const vals = {};
      for (let i = 0; i < G.items.length && ok; i++) for (let j = i + 1; j < G.items.length; j++) {
        const v = Number(r[idx[hdr(G.g, G.items[i], G.items[j])]]);
        if (!v) { ok = false; break; }
        vals[G.items[i] + "|" + G.items[j]] = toA(v);
      }
      if (ok) crs.push(ahp(matrix(G.items, (a, b) => vals[a + "|" + b])).CR);
    });
    if (ok) resp.push({n: n + 1, ts: r[0], A: r, crs: crs, good: crs.every(c => c <= 0.1)});
  });
  const scenario = list => {
    if (!list.length) return null;
    const res = GROUPS.map(G => ahp(matrix(G.items, (a, b) => Math.exp(list.reduce((s, x) =>
      s + Math.log(toA(Number(x.A[idx[hdr(G.g, a, b)]]))), 0) / list.length))));
    const glob = [];
    WS.forEach((ws, c) => ws.forEach((w, i) => glob.push({w: w, c: CATS[c], loc: res[c + 1].w[i], g: res[0].w[c] * res[c + 1].w[i]})));
    return {n: list.length, res: res, glob: glob.sort((a, b) => b.g - a.g)};
  };
  return {resp: resp, all: scenario(resp), good: scenario(resp.filter(x => x.good))};
}

function writeScenario(title, s) {
  const out = [[title], []];
  if (!s) return out.concat([["No valid respondents yet"], []]);
  out.push(["Respondents used", s.n], [], ["Level 1: Category", "Weight", "Rank"]);
  const r1 = s.res[0].w.map(w => s.res[0].w.filter(x => x > w).length + 1);
  CATS.forEach((c, i) => out.push([c, s.res[0].w[i], r1[i]]));
  out.push(["Consistency Ratio (CR)", s.res[0].CR], [], ["Level 2: Local consistency (CR)"]);
  CATS.forEach((c, i) => out.push([c, s.res[i + 1].CR]));
  out.push([], ["Global rank", "Waste", "Category", "Local weight", "Local rank", "Global weight"]);
  s.glob.forEach((x, i) => {
    const ci = CATS.indexOf(x.c), lw = s.res[ci + 1].w;
    out.push([i + 1, x.w, x.c, x.loc, lw.filter(v => v > x.loc).length + 1, x.g]);
  });
  return out.concat([[]]);
}

function buildResults() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName("Responses");
  if (!sh || sh.getLastRow() < 2) return;
  const data = sh.getDataRange().getValues(), a = analyse(data[0], data.slice(1));
  const put = (name, rows) => {
    const s = ss.getSheetByName(name) || ss.insertSheet(name);
    s.clear();
    const w = Math.max.apply(null, rows.map(r => r.length));
    s.getRange(1, 1, rows.length, w).setValues(rows.map(r => r.concat(Array(w - r.length).fill(""))));
    return s;
  };
  put("Respondent CR", [["Response row", "Timestamp", "CR Level 1"].concat(CATS.map(c => "CR " + c), ["Consistent (all CR <= 0.1)"])]
    .concat(a.resp.map(x => [x.n, x.ts].concat(x.crs, [x.good ? "Yes" : "No"]))));
  put("AHP Results", writeScenario("ALL VALID RESPONDENTS (geometric mean)", a.all)
    .concat(writeScenario("ONLY CONSISTENT RESPONDENTS (CR <= 0.1)", a.good)));
}

function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const r = JSON.parse(e.postData.contents);

    // --- Name + email validation and server-side duplicate check ---
    const nameKey = "Name (optional)";
    const emailKey = "Email (optional)";
    const name = String(r[nameKey] || "").trim();
    const email = String(r[emailKey] || "").trim().toLowerCase();
    if (!name) {
      return ContentService.createTextOutput(JSON.stringify({ok: false, error: "Full name is required."})).setMimeType(ContentService.MimeType.JSON);
    }
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      return ContentService.createTextOutput(JSON.stringify({ok: false, error: "A valid email address is required."})).setMimeType(ContentService.MimeType.JSON);
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName("Responses") || ss.insertSheet("Responses");
    if (sh.getLastRow() === 0) { sh.appendRow(["Timestamp"].concat(Object.keys(r))); sh.setFrozenRows(1); }
    const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];

    const ei = h.indexOf(emailKey);
    if (ei >= 0 && sh.getLastRow() > 1) {
      const existing = sh.getRange(2, ei + 1, sh.getLastRow() - 1, 1).getValues().flat()
        .map(x => String(x).trim().toLowerCase()).filter(Boolean);
      if (existing.indexOf(email) !== -1) {
        return ContentService.createTextOutput(JSON.stringify({ok: false, error: "Duplicate email: this response has already been submitted."})).setMimeType(ContentService.MimeType.JSON);
      }
    }
    // ------------------------------------------------------

    sh.appendRow(h.map((k, i) => i === 0 ? new Date() : (r[k] === undefined ? "" : r[k])));
    buildResults();
    return ContentService.createTextOutput(JSON.stringify({ok: true})).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ok: false, error: String(err)})).setMimeType(ContentService.MimeType.JSON);
  } finally { lock.releaseLock(); }
}

function onOpen() { SpreadsheetApp.getUi().createMenu("AHP").addItem("Recalculate results", "buildResults").addToUi(); }
