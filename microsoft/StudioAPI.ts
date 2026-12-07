/**
 * Concept Map Studio API (Office Script)
 * Runs inside "MGMT 400 Concept Map Studio.xlsx". Power Automate calls it with the
 * request the studio sent, and returns what this script returns.
 * Tables: Students, Activity, Submissions, Feedback, DueDates, Settings, Saves, Staff.
 * Staff: emails listed there (professor, TAs) get the instructor view. Everyone else is a student.
 */
function main(workbook: ExcelScript.Workbook, request: string): string {
  type Req = { [k: string]: string | number | boolean | object };
  let r: Req;
  try { r = JSON.parse(request) as Req; } catch (e) { return out({ ok: false, error: "Bad request" }); }
  if (r && typeof r.body === "object" && r.body !== null) r = r.body as Req;
  const when: string = String(r.when || new Date().toISOString());
  const email = String(r.email || "").trim().toLowerCase();

  const tbl = (n: string) => workbook.getTable(n);
  const head = (t: ExcelScript.Table) => t.getHeaderRowRange().getValues()[0].map(x => String(x));
  const data = (t: ExcelScript.Table) => t.getRangeBetweenHeaderAndTotal().getValues();
  const objs = (t: ExcelScript.Table) => { const h = head(t); return data(t).map(row => { const o: { [k: string]: string | number | boolean } = {}; h.forEach((k, i) => o[k] = row[i]); return o; }); };
  const isBlank = (row: (string | number | boolean)[]) => row.every(c => c === "" || c === null);
  const addRow = (t: ExcelScript.Table, values: (string | number)[]) => {
    const v = data(t); const b = v.findIndex(row => isBlank(row));
    if (b >= 0) t.getRangeBetweenHeaderAndTotal().getRow(b).setValues([values]); else t.addRow(-1, values);
  };
  const findRow = (t: ExcelScript.Table, col: string, val: string) => {
    const i = head(t).indexOf(col); return data(t).findIndex(row => String(row[i]).trim().toLowerCase() === val);
  };
  const setCells = (t: ExcelScript.Table, rowIdx: number, vals: { [k: string]: string | number }) => {
    const h = head(t), rng = t.getRangeBetweenHeaderAndTotal();
    Object.keys(vals).forEach(k => { const c = h.indexOf(k); if (c >= 0) rng.getCell(rowIdx, c).setValue(vals[k]); });
  };
  const settings = () => { const s: { [k: string]: string } = {}; objs(tbl("Settings")).forEach(o => s[String(o["Setting"]).trim().toLowerCase()] = String(o["Value"]).trim()); return s; };
  const log = (name: string, metaphor: string, what: string) => addRow(tbl("Activity"), [when, name, email, metaphor, what.slice(0, 250)]);

  const students = tbl("Students");
  const a = String(r.action || "");
  let staffT = tbl("Staff");
  if (!staffT) {
    const ws = workbook.getWorksheet("Staff") || workbook.addWorksheet("Staff");
    ws.getRange("A1:C2").setValues([["Email", "Name", "Role"], ["", "", ""]]);
    staffT = workbook.addTable(ws.getRange("A1:C2"), true); staffT.setName("Staff");
    ws.getRange("A:A").getFormat().setColumnWidth(220); ws.getRange("B:C").getFormat().setColumnWidth(140);
  }
  const staffList = objs(staffT).map(o => String(o["Email"]).trim().toLowerCase()).filter(x => x);
  const role = (e: string) => staffList.indexOf(e) >= 0 ? "staff" : "student";

  if (a === "register") {
    const s = settings(), name = String(r.name || "").trim(), hash = String(r.pinHash || "");
    const code = s["class code"] || "", end = (s["email must end with"] || "").toLowerCase();
    if (!name || name.length > 80) return out({ ok: false, error: "Enter your full name." });
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return out({ ok: false, error: "Enter a valid email." });
    if (end && !email.endsWith(end)) return out({ ok: false, error: "Use your " + end + " email." });
    if (code && String(r.code || "").trim().toLowerCase() !== code.toLowerCase()) return out({ ok: false, error: "That class code is not right. Check with your professor." });
    if (!/^[0-9a-f]{64}$/.test(hash)) return out({ ok: false, error: "Your PIN needs to be 4 to 8 numbers." });
    if (findRow(students, "Email", email) >= 0) return out({ ok: false, error: "That email already has an account. Sign in instead." });
    addRow(students, [email, name, when, when, 1, 0, "", "", "", hash]);
    log(name, "", "Signed up");
    return out({ ok: true, token: hash, name, email, role: role(email) });
  }

  const i = findRow(students, "Email", email);
  const me = i >= 0 ? objs(students)[i] : null;

  if (a === "login") {
    if (!me) return out({ ok: false, error: "No account with that email. Sign up first." });
    if (String(me["PinHash"]) !== String(r.pinHash || "")) return out({ ok: false, error: "That PIN is not right." });
    setCells(students, i, { "Last active": when, "Visits": Number(me["Visits"] || 0) + 1 });
    log(String(me["Name"]), "", "Signed in");
    return out({ ok: true, token: String(me["PinHash"]), name: String(me["Name"]), email, role: role(email) });
  }

  if (!me || String(me["PinHash"]) !== String(r.token || "")) return out({ ok: false, needSignIn: true, error: "Please sign in again." });
  const name = String(me["Name"]);

  if (a === "load") {
    const mine = (t: string, col: string) => objs(tbl(t)).filter(o => String(o[col]).trim().toLowerCase() === email);
    return out({
      ok: true, name, role: role(email),
      saves: mine("Saves", "Email").map(o => ({ Key: o["Key"], Data: o["Data"] })),
      feedback: mine("Feedback", "Email").map(o => ({ Metaphor: o["Metaphor"], Feedback: o["Feedback"], "Last changed": o["Last changed"] })),
      due: objs(tbl("DueDates")),
      settings: objs(tbl("Settings")).map(o => ({ Setting: o["Setting"], Value: o["Value"] }))
    });
  }
  if (a === "save") {
    const key = String(r.key || ""), d = String(r.data || "");
    if (!/^[\w-]{1,40}$/.test(key)) return out({ ok: false, error: "Bad key" });
    if (d.length > 32000) return out({ ok: false, error: "This map is too big to save." });
    const saves = tbl("Saves"), id = email + "|" + key, j = findRow(saves, "Id", id);
    if (j >= 0) setCells(saves, j, { "Data": d, "Updated": when }); else addRow(saves, [id, email, key, d, when]);
    return out({ ok: true });
  }
  if (a === "push") {
    // One request carries everything since the last one: map saves, progress summary and activity.
    const saves = tbl("Saves");
    const upsert = (key: string, d: string) => {
      if (!/^[\w-]{1,40}$/.test(key) || d.length > 32000) return false;
      const id = email + "|" + key, j = findRow(saves, "Id", id);
      if (j >= 0) setCells(saves, j, { "Data": d, "Updated": when }); else addRow(saves, [id, email, key, d, when]);
      return true;
    };
    const list = (Array.isArray(r.saves) ? r.saves.slice(0, 40) : []) as { key?: string, data?: string }[];
    let saved = 0;
    list.forEach(x => { if (upsert(String(x.key || ""), String(x.data || ""))) saved++; });
    if (r.act) upsert("__act", String(r.act));
    if (r.mins !== undefined) setCells(students, i, { "Last active": when, "Visits": Number(r.visits || me["Visits"] || 0), "Minutes": Number(r.mins || 0), "Maps": String(r.maps || ""), "Quizzes": String(r.quizzes || ""), "Submitted": String(r.submitted || "") });
    const ev = (Array.isArray(r.events) ? r.events.slice(0, 50) : []) as { metaphor?: string, e?: string }[];
    ev.forEach(e => log(name, String(e.metaphor || ""), String(e.e || "")));
    return out({ ok: true, saved });
  }
  if (a === "sync") {
    setCells(students, i, { "Last active": when, "Visits": Number(r.visits || me["Visits"] || 0), "Minutes": Number(r.mins || 0), "Maps": String(r.maps || ""), "Quizzes": String(r.quizzes || ""), "Submitted": String(r.submitted || "") });
    const ev = (Array.isArray(r.events) ? r.events.slice(0, 50) : []) as { metaphor?: string, e?: string }[];
    ev.forEach(e => log(name, String(e.metaphor || ""), String(e.e || "")));
    return out({ ok: true });
  }
  if (a === "submit") {
    const metaphor = String(r.metaphor || "");
    addRow(tbl("Submissions"), [when, name, email, metaphor, Number(r.score || 0), Number(r.levels || 0), Number(r.cross || 0), Number(r.pct || 0), String(r.focus || ""), String(r.sentences || "").slice(0, 32000)]);
    if (r.w && typeof r.map === "object") {
      const mk = "sub-" + String(r.w).replace(/[^\w-]/g, "").slice(0, 30), md = JSON.stringify(r.map);
      if (md.length <= 32000) { const saves = tbl("Saves"), id = email + "|" + mk, j = findRow(saves, "Id", id); if (j >= 0) setCells(saves, j, { "Data": md, "Updated": when }); else addRow(saves, [id, email, mk, md, when]); }
    }
    log(name, metaphor, "Submitted map (" + Number(r.score || 0) + "%)");
    return out({ ok: true });
  }

  // Everything below is for the professor and TAs only. Students get "Instructor only".
  if (role(email) !== "staff") return out({ ok: false, error: "Instructor only" });

  if (a === "class") {
    const acts: { [k: string]: string } = {};
    objs(tbl("Saves")).forEach(o => { if (String(o["Key"]) === "__act") acts[String(o["Email"]).trim().toLowerCase()] = String(o["Data"]); });
    const list = objs(students).filter(o => String(o["Email"]).trim() && staffList.indexOf(String(o["Email"]).trim().toLowerCase()) < 0).map(o => {
      const e = String(o["Email"]).trim().toLowerCase();
      return { email: e, name: o["Name"], joined: o["Joined"], last: o["Last active"], visits: o["Visits"], minutes: o["Minutes"], act: acts[e] || "" };
    });
    const sub = objs(tbl("Submissions")).filter(o => String(o["Email"]).trim()).map(o => ({ time: o["Time"], email: String(o["Email"]).trim().toLowerCase(), metaphor: o["Metaphor"], score: o["Map strength %"] }));
    return out({ ok: true, students: list, submissions: sub });
  }
  if (a === "student") {
    const who = String(r.who || "").trim().toLowerCase();
    const saves = objs(tbl("Saves")).filter(o => String(o["Email"]).trim().toLowerCase() === who && /^(map|sub)-/.test(String(o["Key"]))).map(o => ({ Key: o["Key"], Data: o["Data"] }));
    const fb = objs(tbl("Feedback")).filter(o => String(o["Email"]).trim().toLowerCase() === who).map(o => ({ Metaphor: o["Metaphor"], Feedback: o["Feedback"] }));
    const log2 = objs(tbl("Activity")).filter(o => String(o["Email"]).trim().toLowerCase() === who).slice(-15).reverse().map(o => ({ time: o["Time"], metaphor: o["Metaphor"], what: o["What they did"] }));
    return out({ ok: true, saves, feedback: fb, log: log2 });
  }
  if (a === "feedback") {
    const who = String(r.who || "").trim().toLowerCase(), metaphor = String(r.metaphor || ""), text = String(r.text || "").slice(0, 5000);
    if (findRow(students, "Email", who) < 0) return out({ ok: false, error: "No student with that email" });
    const fbT = tbl("Feedback"), fh = head(fbT), ei = fh.indexOf("Email"), mi = fh.indexOf("Metaphor");
    const j = data(fbT).findIndex(row => String(row[ei]).trim().toLowerCase() === who && String(row[mi]).trim().toLowerCase() === metaphor.toLowerCase());
    if (j >= 0) setCells(fbT, j, { "Feedback": text, "Last changed": when }); else addRow(fbT, [who, metaphor, text, when]);
    return out({ ok: true });
  }
  if (a === "setconfig") {
    if (r.ref) {
      const v = String(r.ref); if (["after", "concepts", "open"].indexOf(v) < 0) return out({ ok: false, error: "Bad setting" });
      const st = tbl("Settings"), j = findRow(st, "Setting", "reference maps");
      if (j >= 0) setCells(st, j, { "Value": v }); else addRow(st, ["Reference maps", v, "after, concepts or open"]);
    }
    if (r.due && typeof r.due === "object") {
      const due = r.due as { [k: string]: string }, dt = tbl("DueDates");
      Object.keys(due).forEach(m => { const v = String(due[m] || ""); if (v && !/^\d{4}-\d{2}-\d{2}$/.test(v)) return; const j = findRow(dt, "Metaphor", m.toLowerCase()); if (j >= 0) setCells(dt, j, { "Due date": v }); });
    }
    log(name, "", "Changed studio settings");
    return out({ ok: true });
  }
  return out({ ok: false, error: "Unknown action" });
}
function out(o: object): string { return JSON.stringify(o); }
