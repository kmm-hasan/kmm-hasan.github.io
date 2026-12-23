/**
 * TECHNICAL TEAM TASK CALENDAR - daily reminder emails
 *
 * Paste this whole script into Excel for the web (Automate > New Script) in Team_Task_Calendar.xlsx and save it
 * as "Task reminders". A Power Automate flow runs it every working morning and sends the emails it returns.
 *
 * Run it once by hand after saving. That first run:
 *  - adds a "People" tab (Person | Name | Email | Reminders | Team summary) for you to fill in,
 *  - adds a "Remind (days before)" column to each person's tab,
 *  - adds "Pre Req" to the Category dropdown.
 *
 * Only tasks with a number in "Remind (days before)" are emailed (0 = on the day, 3 = from 3 days before; blank = no email).
 * Each email lists, for one person: tasks overdue (last 7 calendar days, not ticked), tasks due today, and tasks
 * coming up within that task's "Remind (days before)". Ticks from the Done Log are skipped. While someone is on
 * leave, their tasks go to the person covering them. "Team summary = Yes" also sends that person the whole team's list.
 */

interface Email { to: string; subject: string; body: string; }

const TRACK_FROM = "2026-12-21";   // same as the calendar page: repeating tasks before this date are ignored
const CALENDAR_LINK = "";          // optional: paste the calendar page's SharePoint link here to add a button
const OVERDUE_DAYS = 7;            // how far back to list missed tasks (calendar days)
const DAILY_WEEKENDS = false;      // false = Daily tasks are Monday to Friday, like the page
const SKIP_TABS = ["read me", "summary", "leave", "lists", "done log", "people"];
const DATE_COLS = ["due / start date", "due/start date", "due or start date", "start / due date", "due date", "start date", "date", "due"];
const NEW_CATEGORIES = ["Pre Req"];
// UK (England & Wales) bank holidays: no emails, and Daily tasks are not expected. Remove any day your site works.
const HOLIDAYS = ["2026-12-25", "2026-12-28", "2027-01-01", "2027-03-26", "2027-03-29", "2027-05-03", "2027-05-31", "2027-08-30", "2027-12-27", "2027-12-28"];

interface Rule { owner: string; task: string; freq: string; start: number; end: number; dates: number[]; remind: number; priority: string; category: string; notes: string; }
interface Occ { rule: Rule; day: number; n: number; }
interface Leave { person: string; start: number; end: number; cover: string; }
interface Person { code: string; name: string; email: string; reminders: boolean; summary: boolean; }

function main(workbook: ExcelScript.Workbook): Email[] {
  const today = Math.floor(Date.now() / 864e5);   // day number (days since 1 Jan 1970)
  const trackFrom = parseDay(TRACK_FROM);
  if (HOLIDAYS.map(parseDay).indexOf(today) >= 0 || dow(today) === 0 || dow(today) === 6) { console.log("Bank holiday or weekend: no emails today."); return []; }
  const firstRun = setup(workbook);
  if (firstRun) return [];

  const rules: Rule[] = [];
  const leave: Leave[] = [];
  const done = new Map<string, boolean>();
  const people: Person[] = [];

  workbook.getWorksheets().forEach((ws) => {
    const name = ws.getName().trim(), lname = name.toLowerCase();
    const used = ws.getUsedRange(true);
    if (!used) return;
    const rows = used.getValues();
    if (lname === "leave") { readLeave(rows, leave); return; }
    if (lname === "done log") { readDone(rows, done); return; }
    if (lname === "people") { readPeople(rows, people); return; }
    if (SKIP_TABS.indexOf(lname) >= 0) return;
    readTasks(name, rows, rules);
  });

  console.log("Today is " + fmt(today) + ". Tasks with a Remind number: " + rules.length + (rules.length ? " (" + rules.map((r) => r.owner + ": " + r.task + ", " + r.freq + " from " + fmt(r.start) + ", remind " + r.remind).join("; ") + ")" : ". Put a number (0 = on the day) in the Remind (days before) column to get emails."));
  console.log("People with email: " + people.filter((p) => p.email).map((p) => p.code + (p.reminders ? "" : " (reminders off)")).join(", "));
  const from = Math.max(today - OVERDUE_DAYS, trackFrom), maxR = rules.reduce((m, r) => Math.max(m, r.remind), 0);
  const occ: Occ[] = [];
  rules.forEach((r) => occDays(r, from, today + maxR, trackFrom).forEach((d) => {
    if (d > today + r.remind) return;
    if (done.get(nk(r.owner + "|" + r.task) + "|" + iso(d)) === true) return;
    occ.push({ rule: r, day: d, n: 1 });
  }));
  // one-off tasks stay on the overdue list until ticked (up to 30 days), like on the calendar page
  rules.forEach((r) => { if (r.freq === "Once" && r.start < from && r.start >= trackFrom && r.start >= today - 30 && done.get(nk(r.owner + "|" + r.task) + "|" + iso(r.start)) !== true) occ.push({ rule: r, day: r.start, n: 1 }); });

  // a repeating task missed on several days is listed once, with a count
  const seen = new Map<Rule, Occ>(), occ2: Occ[] = [];
  occ.sort((a, b) => a.day - b.day).forEach((x) => {
    if (x.day < today && x.rule.freq !== "Once") { const f = seen.get(x.rule); if (f) { f.n++; return; } seen.set(x.rule, x); }
    occ2.push(x);
  });
  occ.length = 0; occ2.forEach((x) => occ.push(x));

  console.log("Reminders due now: " + (occ.length ? occ.map((x) => x.rule.owner + ": " + x.rule.task + " (" + fmt(x.day) + ")").join("; ") : "none"));
  const byCode = new Map<string, Person>();
  people.forEach((p) => byCode.set(p.code.toLowerCase(), p));
  const emails: Email[] = [];
  const recipients = new Map<string, Occ[]>();
  const owners: string[] = [];
  rules.forEach((r) => { if (owners.indexOf(r.owner) < 0) owners.push(r.owner); });

  owners.forEach((o) => {
    const mine = occ.filter((x) => x.rule.owner === o);
    if (!mine.length) return;
    const lv = leave.filter((l) => l.person.toLowerCase() === o.toLowerCase() && l.start <= today && l.end >= today)[0];
    const to = lv && lv.cover ? lv.cover : (lv ? "" : o);
    if (!to) return;
    const list = recipients.get(to.toLowerCase()) || [];
    recipients.set(to.toLowerCase(), list.concat(mine));
  });

  recipients.forEach((list, code) => {
    const p = byCode.get(code) || people.filter((x) => x.name.toLowerCase() === code)[0];   // "Covered by" may hold a code or a name
    if (!p || !p.email || !p.reminders) return;
    const od = list.filter((x) => x.day < today).length, td = list.filter((x) => x.day === today).length;
    if (!od && !td && !list.length) return;
    emails.push({
      to: p.email,
      subject: "Task reminder " + fmt(today) + ": " + [td ? td + " due today" : "", od ? od + " overdue" : "", list.length - td - od ? (list.length - td - od) + " coming up" : ""].filter((x) => x).join(", "),
      body: page("Good morning " + esc(p.name || p.code) + ",", sections(list, today, p.code), today)
    });
  });

  const allOcc = occ.filter((x) => x.day <= today);
  people.filter((p) => p.summary && p.email).forEach((p) => {
    if (!allOcc.length) return;
    let html = "";
    owners.forEach((o) => {
      const mine = allOcc.filter((x) => x.rule.owner === o);
      if (!mine.length) return;
      const lv = leave.filter((l) => l.person.toLowerCase() === o.toLowerCase() && l.start <= today && l.end >= today)[0];
      html += "<h3 style=\"margin:18px 0 6px;font:700 15px Segoe UI,Arial\">" + esc(o) + (lv ? " <span style=\"font-weight:400;color:#B45309\">(on leave" + (lv.cover ? ", " + esc(lv.cover) + " covering" : "") + ")</span>" : "") + "</h3>" + table(mine, today, false);
    });
    const od = allOcc.filter((x) => x.day < today).length;
    emails.push({
      to: p.email,
      subject: "Team tasks for " + fmt(today) + ": " + allOcc.filter((x) => x.day === today).length + " due today" + (od ? ", " + od + " overdue" : ""),
      body: page("Team summary", html, today)
    });
  });
  console.log(emails.length ? emails.length + " email(s) ready: " + emails.map((e) => e.to).join(", ") : "No emails to send today (or no emails filled in on the People tab).");
  return emails;
}

/* ---------- first-run setup ---------- */
function setup(wb: ExcelScript.Workbook): boolean {
  let first = false;
  const personTabs: ExcelScript.Worksheet[] = [];
  wb.getWorksheets().forEach((ws) => {
    if (SKIP_TABS.indexOf(ws.getName().trim().toLowerCase()) >= 0) return;
    const used = ws.getUsedRange(true); if (!used) return;
    if (header(used.getValues())) personTabs.push(ws);
  });
  console.log("Person tabs found: " + personTabs.map((t) => t.getName()).join(", "));
  try {
    if (!wb.getWorksheet("People")) {
      first = true;
      const ws = wb.addWorksheet("People");
      const data: string[][] = [["Person", "Name", "Email", "Reminders", "Team summary"]];
      personTabs.forEach((t) => data.push([t.getName().trim(), "", "", "Yes", "No"]));
      ws.getRangeByIndexes(0, 0, data.length, 5).setValues(data);
      const hd = ws.getRange("A1:E1"); hd.getFormat().getFill().setColor("#14304F"); hd.getFormat().getFont().setColor("#FFFFFF"); hd.getFormat().getFont().setBold(true);
      ws.getRange("A:A").getFormat().setColumnWidth(70); ws.getRange("B:B").getFormat().setColumnWidth(140); ws.getRange("C:C").getFormat().setColumnWidth(240); ws.getRange("D:E").getFormat().setColumnWidth(100);
      ws.activate();
      console.log("Added the People tab. Fill in each person's name and email, then run the flow.");
    }
  } catch (e) { console.log("Could not add the People tab: " + String(e)); }
  try {
    const p = wb.getWorksheet("People");
    if (p) p.getRange("D2:E200").getDataValidation().setRule({ list: { inCellDropDown: true, source: "Yes,No" } });
  } catch (e) { console.log("(Yes/No dropdown on People skipped: " + String(e) + ")"); }
  personTabs.forEach((ws) => {
    try {
      const used = ws.getUsedRange(true); if (!used) return;
      const h = header(used.getValues()); if (!h) return;
      if (h.cols.indexOf("remind (days before)") >= 0) return;
      const c = used.getColumnIndex() + used.getColumnCount(), r = used.getRowIndex() + h.row;
      const cell = ws.getCell(r, c); cell.setValue("Remind (days before)");
      cell.getFormat().getFont().setBold(true); cell.getFormat().setColumnWidth(120);
      try { const src = ws.getCell(r, c - 1); cell.getFormat().getFill().setColor(src.getFormat().getFill().getColor()); cell.getFormat().getFont().setColor(src.getFormat().getFont().getColor()); } catch (e2) { }
      console.log("Added 'Remind (days before)' to " + ws.getName());
    } catch (e) { console.log("Could not add the Remind column to " + ws.getName() + ": " + String(e)); }
  });
  try { addCategories(wb); } catch (e) { console.log("Could not add the new category: " + String(e)); }
  return first;
}
function addCategories(wb: ExcelScript.Workbook) {
  const lists = wb.getWorksheet("Lists"); if (!lists) return;
  const used = lists.getUsedRange(true); if (!used) return;
  const vals = used.getValues(); let c = -1;
  (vals[0] || []).forEach((v, i) => { if (String(v).trim().toLowerCase() === "category") c = i; });
  if (c < 0) return;
  const have: string[] = []; let last = 0;
  for (let r = 1; r < vals.length; r++) { const v = String(vals[r][c]).trim(); if (v) { have.push(v.toLowerCase()); last = r; } }
  // Insert each new name just above the last item in the list (e.g. above "Other"). Inserting inside the
  // range makes Excel stretch every Category dropdown to include it, so the dropdowns don't need rebuilding.
  NEW_CATEGORIES.forEach((n) => {
    // an earlier version of this script put the name below the list, outside the dropdown: move it up
    if (have.length > 1 && have[have.length - 1] === n.toLowerCase()) {
      lists.getCell(last, c).setValue(""); have.pop(); last--;
      while (last > 1 && !String(vals[last][c]).trim()) last--;
    }
    if (have.indexOf(n.toLowerCase()) >= 0) return;
    const cell = lists.getCell(last, c);
    cell.insert(ExcelScript.InsertShiftDirection.down);
    lists.getCell(last, c).setValue(n);
    last++; have.push(n.toLowerCase());
    console.log("Added " + n + " to the Category list");
  });
}

/* ---------- reading the workbook ---------- */
function header(rows: (string | number | boolean)[][]): { row: number; cols: string[] } | null {
  for (let i = 0; i < Math.min(rows.length, 15); i++) {
    const low = rows[i].map((c) => String(c).replace(/\s+/g, " ").trim().toLowerCase());
    if (low.indexOf("task") >= 0 && DATE_COLS.some((k) => low.indexOf(k) >= 0)) return { row: i, cols: low };
  }
  return null;
}
function colOf(cols: string[], names: string[]): number { for (const n of names) { const j = cols.indexOf(n); if (j >= 0) return j; } return -1; }
function readTasks(owner: string, rows: (string | number | boolean)[][], out: Rule[]) {
  const h = header(rows); if (!h) return;
  const cT = colOf(h.cols, ["task"]), cD = colOf(h.cols, DATE_COLS), cF = colOf(h.cols, ["frequency", "repeat", "repeats", "freq"]);
  const cE = colOf(h.cols, ["end date", "repeat until", "until", "stop date"]);
  let cR = colOf(h.cols, ["remind (days before)", "remind", "reminder", "remind days"]);
  if (cR < 0) h.cols.forEach((c, i) => { if (cR < 0 && c.indexOf("remind") === 0) cR = i; });
  if (cR < 0) console.log(owner + ": no 'Remind (days before)' heading found in the header row");
  const cP = colOf(h.cols, ["priority"]), cC = colOf(h.cols, ["category"]), cN = colOf(h.cols, ["notes", "note"]);
  for (let i = h.row + 1; i < rows.length; i++) {
    const r = rows[i], task = clean(r[cT]); if (!task) continue;
    const dates = dayList(r[cD]); if (!dates.length) continue;
    const freq = normFreq(cF >= 0 ? r[cF] : "", r[cD]);
    // Only tasks with a number in "Remind (days before)" get emails: 0 = on the day, 3 = from 3 days before. Blank = no email.
    const rv = cR >= 0 ? String(r[cR]).trim() : "";
    if (rv === "" || isNaN(Number(rv))) continue;
    const rem = Math.max(0, Math.min(60, Math.round(Number(rv))));
    out.push({ owner: clean(owner), task: task, freq: freq, start: dates[0], end: cE >= 0 ? toDay(r[cE]) : NaN, dates: dates, remind: rem,
      priority: cP >= 0 ? String(r[cP]).trim() : "", category: cC >= 0 ? String(r[cC]).trim() : "", notes: cN >= 0 ? String(r[cN]).trim() : "" });
  }
}
function readLeave(rows: (string | number | boolean)[][], out: Leave[]) {
  for (let i = 0; i < Math.min(rows.length, 15); i++) {
    const low = rows[i].map((c) => String(c).trim().toLowerCase());
    const cP = low.indexOf("person"), cS = low.indexOf("start date"), cE = low.indexOf("end date"); let cC = low.indexOf("covered by"); if (cC < 0) cC = low.indexOf("cover");
    if (cP < 0 || cS < 0) continue;
    for (let r = i + 1; r < rows.length; r++) {
      const p = String(rows[r][cP]).trim(), s = toDay(rows[r][cS]); let e = cE >= 0 ? toDay(rows[r][cE]) : s; if (isNaN(e)) e = s;
      if (p && !isNaN(s)) out.push({ person: p, start: Math.min(s, e), end: Math.max(s, e), cover: cC >= 0 ? String(rows[r][cC]).trim() : "" });
    }
    return;
  }
}
function readDone(rows: (string | number | boolean)[][], out: Map<string, boolean>) {
  for (let i = 0; i < Math.min(rows.length, 15); i++) {
    const low = rows[i].map((c) => String(c).trim().toLowerCase()), c = low.indexOf("ticks");
    if (c < 0) continue;
    const re = /(done|undo)\s*\|\s*(\d{4}-\d{1,2}-\d{1,2}|\d{1,2}\/\d{1,2}\/\d{2,4})\s*\|([\s\S]*?)(?=(?:done|undo)\s*\|\s*\d|$)/gi;
    for (let r = i + 1; r < rows.length; r++) {
      const txt = String(rows[r][c]); let m: RegExpExecArray | null; re.lastIndex = 0;
      while ((m = re.exec(txt)) !== null) {
        const d = toDay(m[2]), rest = m[3].replace(/[\s;,]+$/, "").trim();
        if (!isNaN(d) && rest.indexOf("|") > 0) out.set(nk(rest) + "|" + iso(d), !/^undo/i.test(m[1]));
      }
    }
    return;
  }
}
function readPeople(rows: (string | number | boolean)[][], out: Person[]) {
  const low = (rows[0] || []).map((c) => String(c).trim().toLowerCase());
  const cP = low.indexOf("person"), cN = low.indexOf("name"), cE = low.indexOf("email"), cR = low.indexOf("reminders"), cS = low.indexOf("team summary");
  if (cP < 0 || cE < 0) return;
  for (let r = 1; r < rows.length; r++) {
    const code = String(rows[r][cP]).trim(); if (!code) continue;
    out.push({ code: code, name: cN >= 0 ? String(rows[r][cN]).trim() : "", email: String(rows[r][cE]).trim(),
      reminders: cR < 0 || !/^n/i.test(String(rows[r][cR]).trim()), summary: cS >= 0 && /^y/i.test(String(rows[r][cS]).trim()) });
  }
}

/* ---------- repeating tasks ---------- */
function occDays(r: Rule, a: number, b: number, track: number): number[] {
  const out: number[] = [];
  if (r.freq === "Once") return r.start >= a && r.start <= b ? [r.start] : [];
  let lo = Math.max(a, track), hi = b;
  if (!isNaN(r.end)) hi = Math.min(hi, r.end);
  if (r.freq === "Specific dates") return r.dates.filter((d) => d >= lo && d <= hi);
  lo = Math.max(lo, r.start);
  if (lo > hi) return out;
  if (r.freq === "Daily") { for (let d = lo; d <= hi; d++) { const w = dow(d); if ((DAILY_WEEKENDS || (w !== 0 && w !== 6)) && HOLIDAYS.map(parseDay).indexOf(d) < 0) out.push(d); } return out; }
  if (r.freq === "Weekly" || r.freq === "Fortnightly") {
    const step = r.freq === "Weekly" ? 7 : 14;
    for (let d = r.start + Math.ceil((lo - r.start) / step) * step; d <= hi; d += step) out.push(d);
    return out;
  }
  const ms = r.freq === "Monthly" ? 1 : r.freq === "Quarterly" ? 3 : 12;
  const s = new Date(r.start * 864e5), l = new Date(lo * 864e5);
  let n = Math.max(0, Math.floor(((l.getUTCFullYear() - s.getUTCFullYear()) * 12 + l.getUTCMonth() - s.getUTCMonth()) / ms) - 1);
  for (let g = 0; g < 500; g++, n++) {
    const y = s.getUTCFullYear(), m = s.getUTCMonth() + n * ms, last = new Date(Date.UTC(y, m + 1, 0)).getUTCDate();
    const d = Math.floor(Date.UTC(y, m, Math.min(s.getUTCDate(), last)) / 864e5);
    if (d > hi) break; if (d >= lo) out.push(d);
  }
  return out;
}
function normFreq(f: string | number | boolean, cell: string | number | boolean): string {
  const s = String(f || "").trim().toLowerCase();
  if (!s) return /[,;]/.test(String(cell)) ? "Specific dates" : "Once";
  if (/^spec|dates|^custom/.test(s)) return "Specific dates";
  if (/^dai|every ?day|working ?day/.test(s)) return "Daily";
  if (/fort|bi-?week|2 ?week/.test(s)) return "Fortnightly";
  if (/^week/.test(s)) return "Weekly";
  if (/^quar|3 ?month/.test(s)) return "Quarterly";
  if (/^month/.test(s)) return "Monthly";
  if (/^(year|annual)/.test(s)) return "Yearly";
  return "Once";
}

/* ---------- dates (whole days, no time zones) ---------- */
function toDay(v: string | number | boolean): number {
  if (typeof v === "number" && isFinite(v) && v > 0) return Math.floor(v) - 25569;
  const s = String(v).trim(); let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return Math.floor(Date.UTC(+m[1], +m[2] - 1, +m[3]) / 864e5);
  m = s.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{2,4})/);
  if (m) { let y = +m[3]; if (y < 100) y += 2000; return Math.floor(Date.UTC(y, +m[2] - 1, +m[1]) / 864e5); }
  return NaN;
}
function dayList(v: string | number | boolean): number[] {
  if (typeof v === "number") { const d = toDay(v); return isNaN(d) ? [] : [d]; }
  const out: number[] = [];
  String(v).split(/[,;\n]+/).forEach((p) => { const d = toDay(p.trim()); if (!isNaN(d) && out.indexOf(d) < 0) out.push(d); });
  return out.sort((a, b) => a - b);
}
function parseDay(s: string): number { const d = toDay(s); return isNaN(d) ? 0 : d; }
function dow(d: number): number { return (d + 4) % 7; }
function iso(d: number): string { return new Date(d * 864e5).toISOString().slice(0, 10); }
const DAY3 = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"], MON = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
function fmt(d: number): string { const x = new Date(d * 864e5); return DAY3[x.getUTCDay()] + " " + x.getUTCDate() + " " + MON[x.getUTCMonth()]; }

/* ---------- text ---------- */
function clean(v: string | number | boolean): string { return String(v == null ? "" : v).replace(/[;|\r\n]+/g, " ").replace(/\s+/g, " ").trim(); }
function nk(k: string): string {
  return k.replace(/[\u2018\u2019\u201A\u201B\u02BC`\u00B4]/g, "'").replace(/[\u201C\u201D]/g, "\"").replace(/[\u2013\u2014]/g, "-").replace(/\u00A0/g, " ")
    .toLowerCase().replace(/\s+/g, " ").replace(/\s*\|\s*/g, "|").trim();
}
function esc(s: string): string { return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;"); }

/* ---------- email layout ---------- */
function sections(list: Occ[], today: number, me: string): string {
  const od = list.filter((x) => x.day < today), td = list.filter((x) => x.day === today), up = list.filter((x) => x.day > today);
  let h = "";
  if (od.length) h += sec("Overdue", "#B91C1C", od, today, me);
  if (td.length) h += sec("Due today", "#1D4ED8", td, today, me);
  if (up.length) h += sec("Coming up", "#475569", up, today, me);
  return h || "<p>Nothing due today.</p>";
}
function sec(title: string, color: string, list: Occ[], today: number, me: string): string {
  return "<h3 style=\"margin:18px 0 6px;font:700 15px Segoe UI,Arial;color:" + color + "\">" + title + " (" + list.length + ")</h3>" + table(list, today, true, me);
}
function table(list: Occ[], today: number, showOwnerIfOther: boolean, me?: string): string {
  list.sort((a, b) => a.day - b.day || (a.rule.priority === "High" ? -1 : 0) - (b.rule.priority === "High" ? -1 : 0) || (a.rule.task < b.rule.task ? -1 : 1));
  let h = "<table cellpadding=\"7\" cellspacing=\"0\" style=\"border-collapse:collapse;width:100%;max-width:680px;font:14px Segoe UI,Arial\">";
  list.forEach((x) => {
    const r = x.rule, late = today - x.day;
    const when = x.n > 1 ? "Missed " + x.n + " times since " + fmt(x.day) : x.day < today ? late + (late === 1 ? " day" : " days") + " overdue" : x.day === today ? "Today" : fmt(x.day) + " (in " + (x.day - today) + (x.day - today === 1 ? " day)" : " days)");
    const forWho = showOwnerIfOther && me && r.owner.toLowerCase() !== me.toLowerCase() ? " <span style=\"color:#B45309\">(covering " + esc(r.owner) + ")</span>" : "";
    h += "<tr style=\"border-bottom:1px solid #E2E8F0\"><td style=\"width:22px;color:" + (r.priority === "High" ? "#DC2626" : "#94A3B8") + "\">" + (r.priority === "High" ? "&#9873;" : "&#9675;") + "</td>" +
      "<td><b>" + esc(r.task) + "</b>" + forWho + (r.notes ? "<br><span style=\"color:#64748B;font-size:12px\">" + esc(r.notes) + "</span>" : "") + "</td>" +
      "<td style=\"color:#64748B;font-size:12px;white-space:nowrap\">" + esc(r.category) + (r.freq !== "Once" ? " &middot; " + esc(r.freq) : "") + "</td>" +
      "<td style=\"white-space:nowrap;font-weight:600;color:" + (x.day < today ? "#B91C1C" : x.day === today ? "#1D4ED8" : "#334155") + "\">" + when + "</td></tr>";
  });
  return h + "</table>";
}
function page(greeting: string, inner: string, today: number): string {
  return "<div style=\"font:14px Segoe UI,Arial;color:#0F172A\"><p style=\"font-size:15px\">" + greeting + "</p><p style=\"color:#475569\">Tasks from the Technical Team calendar for " + fmt(today) + ". Tick them off on the calendar page once done.</p>" +
    inner + (CALENDAR_LINK ? "<p style=\"margin-top:20px\"><a href=\"" + esc(CALENDAR_LINK) + "\" style=\"background:#2563EB;color:#fff;padding:9px 16px;border-radius:8px;text-decoration:none;font-weight:600\">Open the calendar</a></p>" : "") +
    "<p style=\"color:#94A3B8;font-size:12px;margin-top:22px\">Sent automatically every working morning. To change who gets these, edit the People tab in Team_Task_Calendar.xlsx.</p></div>";
}
