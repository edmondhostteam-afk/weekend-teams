/*
 * Readers for the Rock exports Host Team Hub imports, for the browser (the Import from Rock panel on the Settings
 * page) and for Node (the tests). They match tools/rock_exports.py line for line, so a file read here sends the
 * script the same rows as `npm run import`: change both together. tests/test_readers_match.py checks that they agree.
 *
 * Each reader returns { kind, rows, weekend, exported, source, facts[, range] }. Rows hold ONLY the fields the
 * script's Import.gs reads. Phone numbers, emails, addresses, birth dates, T-shirt sizes and parents' names are never
 * read out of the files, so they never leave the computer.
 *
 *   roster      Schedule Roster PDF (Group Scheduling > Roster > Print)       needs pdf.js, passed in
 *   members     Serving Rosters report export (.xlsx)
 *   attendance  Attendance in Date Range export (.xlsx)
 *   bgc         Expiring background check list (.xlsx)
 *   checkins    Tableau "Volunteer Weekly Checkins" crosstab (.xlsx)
 *   care        Tableau "Volunteer Span of Care > Volunteer Follow Up" crosstab (.csv, UTF-16, or .xlsx)
 *
 * Spreadsheets are read with the browser's own unzip (DecompressionStream) and plain text matching on the sheet's
 * XML, so no outside code ever sees a file. The roster PDF needs Mozilla's pdf.js, which the Settings page loads from
 * cdnjs with an integrity check; it reads the PDF in the browser too.
 */
(function (root) {
  "use strict";

  const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
  const ABBR = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"];
  const SERV = /^(Saturday|Sunday|Friday|Monday|Tuesday|Wednesday|Thursday) \d{1,2}:\d{2}\s?(AM|PM)$/;
  const DAY = { sun: "Sunday", sat: "Saturday", fri: "Friday", mon: "Monday", tue: "Tuesday", wed: "Wednesday", thu: "Thursday" };
  const CHECK = "";            // tabler-icons' check mark, drawn beside a confirmed name
  const DECLINED = "ff5b5b";         // the red of a declined line's box
  // The status box at the start of each line: Safari's PDF writes tabler-icons' square as "#", Chrome's its own code.
  // Chrome's PDF also drops the italic from an absent name, but the box stays gray either way.
  const BOX = ["#", "\ueb2c"];
  const ABSENT = "808080";

  const count = list => { const c = {}; list.forEach(x => { c[x] = (c[x] || 0) + 1; }); return c; };
  const mostCommon = list => Object.fromEntries(Object.entries(count(list)).sort((a, b) => b[1] - a[1]));
  const pad = n => String(n).padStart(2, "0");
  const isoDay = d => d.getUTCFullYear() + "-" + pad(d.getUTCMonth() + 1) + "-" + pad(d.getUTCDate());
  function localStamp(ms) { const d = new Date(ms); return d.getFullYear() + "-" + pad(d.getMonth() + 1) + "-" + pad(d.getDate()) + " " + pad(d.getHours()) + ":" + pad(d.getMinutes()); }
  function todayIso() { const d = new Date(); return d.getFullYear() + "-" + pad(d.getMonth() + 1) + "-" + pad(d.getDate()); }

  // ---------- unzipping (an .xlsx is a zip of XML files) ----------

  async function inflate(bytes) {
    const ds = new DecompressionStream("deflate-raw");
    const out = new Response(new Blob([bytes]).stream().pipeThrough(ds));
    return new Uint8Array(await out.arrayBuffer());
  }

  /** The named files inside a zip, as text. Reads the central directory, so streamed zips work too. */
  async function unzip(buf, want) {
    const u8 = new Uint8Array(buf), dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    let end = -1;
    for (let i = u8.length - 22; i >= Math.max(0, u8.length - 66000); i--) if (dv.getUint32(i, true) === 0x06054b50) { end = i; break; }
    if (end < 0) throw new Error("This isn’t a readable .xlsx file.");
    let p = dv.getUint32(end + 16, true);
    const n = dv.getUint16(end + 10, true), out = {}, dec = new TextDecoder();
    for (let k = 0; k < n; k++) {
      if (dv.getUint32(p, true) !== 0x02014b50) throw new Error("This .xlsx file is damaged.");
      const method = dv.getUint16(p + 10, true), size = dv.getUint32(p + 20, true);
      const nameLen = dv.getUint16(p + 28, true), extraLen = dv.getUint16(p + 30, true), commentLen = dv.getUint16(p + 32, true);
      const local = dv.getUint32(p + 42, true), name = dec.decode(u8.subarray(p + 46, p + 46 + nameLen));
      p += 46 + nameLen + extraLen + commentLen;
      if (!want(name)) continue;
      const start = local + 30 + dv.getUint16(local + 26, true) + dv.getUint16(local + 28, true);
      const raw = u8.subarray(start, start + size);
      out[name] = dec.decode(method === 0 ? raw : method === 8 ? await inflate(raw) : (() => { throw new Error("This .xlsx uses a compression Host Team Hub can’t read."); })());
    }
    return out;
  }

  // ---------- spreadsheets ----------

  const unesc = s => s.replace(/&(#x[0-9a-f]+|#\d+|lt|gt|amp|quot|apos);/gi, (m, e) => {
    const l = e.toLowerCase();
    return l === "lt" ? "<" : l === "gt" ? ">" : l === "amp" ? "&" : l === "quot" ? "\"" : l === "apos" ? "'" : String.fromCodePoint(l[1] === "x" ? parseInt(l.slice(2), 16) : parseInt(l.slice(1), 10));
  });
  const attrs = s => { const a = {}; s.replace(/([\w:]+)="([^"]*)"/g, (m, k, v) => { a[k] = unesc(v); }); return a; };
  const texts = s => { let t = ""; s.replace(/<rPh\b[\s\S]*?<\/rPh>/g, "").replace(/<t\b[^>]*>([\s\S]*?)<\/t>/g, (m, v) => { t += unesc(v); }); return t; };
  function colIndex(ref) { let n = 0; for (const ch of ref.replace(/\d+$/, "")) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; }

  /**
   * The workbook's active sheet as rows of cells. A cell is { t: "s" (text) | "n" (number) | "b", v: its text },
   * or null when empty. Numbers stay as the text Excel wrote; dates are numbers until a reader asks for one.
   */
  async function cells(buf) {
    const files = await unzip(buf, name => /^xl\/(workbook\.xml|_rels\/workbook\.xml\.rels|sharedStrings\.xml|worksheets\/[^/]+\.xml)$/.test(name));
    const wb = files["xl/workbook.xml"] || "";
    const sheets = [...wb.matchAll(/<sheet\b([^>]*)\/?>/g)].map(m => attrs(m[1]));
    const view = (wb.match(/<workbookView\b([^>]*)/) || [])[1];
    const active = sheets[Number((view && attrs(view).activeTab) || 0)] || sheets[0];
    let path = "xl/worksheets/sheet1.xml";
    if (active) {
      const rels = files["xl/_rels/workbook.xml.rels"] || "";
      const rel = [...rels.matchAll(/<Relationship\b([^>]*)\/?>/g)].map(m => attrs(m[1])).find(r => r.Id === active["r:id"]);
      if (rel) path = rel.Target.startsWith("/") ? rel.Target.slice(1) : "xl/" + rel.Target.replace(/^\.\//, "");
    }
    const xml = files[path];
    if (!xml) throw new Error("Couldn’t find the sheet in this .xlsx file.");
    const shared = [...(files["xl/sharedStrings.xml"] || "").matchAll(/<si>([\s\S]*?)<\/si>/g)].map(m => texts(m[1]));
    const rows = [];
    for (const m of xml.matchAll(/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g)) {
      const r = Number(attrs(m[1]).r || rows.length + 1) - 1, row = [];
      for (const c of (m[2] || "").matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const a = attrs(c[1]), body = c[2] || "", v = (body.match(/<v>([\s\S]*?)<\/v>/) || [])[1];
        const j = a.r ? colIndex(a.r) : row.length;
        let cell = null;
        if (a.t === "s") cell = v === undefined ? null : { t: "s", v: shared[Number(v)] || "" };
        else if (a.t === "inlineStr") cell = { t: "s", v: texts(body) };
        else if (a.t === "str") cell = { t: "s", v: v === undefined ? "" : unesc(v) };
        else if (a.t === "b") cell = v === undefined ? null : { t: "b", v: v === "1" ? "True" : "False" };
        else if (a.t === "e") cell = null;
        else if (v !== undefined && v !== "") cell = { t: "n", v: v };
        row[j] = cell;
      }
      rows[r] = row;
    }
    for (let i = 0; i < rows.length; i++) if (!rows[i]) rows[i] = [];
    return rows;
  }

  const norm = h => String(h === null || h === undefined ? "" : h).toLowerCase().replace(/[^a-z0-9]/g, "");
  const text = c => (c ? c.v : "");

  /** (normalized header, rows keyed by normalized header, the rows above the header), as tools/rock_exports._sheet. */
  async function sheet(buf, label) {
    const rows = await cells(buf);
    for (let i = 0; i < Math.min(10, rows.length); i++) {
      const r = rows[i];
      if (r.filter(c => c && c.t === "s" && c.v.trim()).length >= 4) {
        const head = Array.from(r, c => norm(c ? c.v : ""));
        const body = [];
        for (const r2 of rows.slice(i + 1)) {
          if (!r2.some(c => c && String(c.v).trim() !== "")) continue;
          const d = {};
          head.forEach((h, j) => { if (h && !(h in d)) d[h] = r2[j] || null; });
          body.push(d);
        }
        return { head, body, top: rows.slice(0, i) };
      }
    }
    throw new Error("Couldn’t find the header row in " + label);
  }

  /** A cell's text with runs of white space made single, as rock_exports._s. */
  function s(c) {
    if (!c) return "";
    let v = c.v;
    if (c.t === "n" && !/^-?\d+$/.test(v)) { const x = Number(v); v = Number.isInteger(x) ? x.toFixed(1) : String(x); }
    return String(v).replace(/\s+/g, " ").trim();
  }

  /** A date cell as YYYY-MM-DD ("" if blank). Excel keeps dates as day counts from 1899-12-30; Rock sometimes writes M/D/YYYY. */
  function ymd(c) {
    if (!c || c.v === "") return "";
    if (c.t === "n") return isoDay(new Date(Math.round((Math.floor(Number(c.v)) - 25569) * 86400000)));
    const v = s(c);
    let m = v.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (m) return m[1] + "-" + m[2] + "-" + m[3];
    m = v.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/);
    if (m) { let y = Number(m[3]); if (y < 100) y += 2000; return y + "-" + pad(m[1]) + "-" + pad(m[2]); }
    throw new Error("Couldn’t read the date " + JSON.stringify(v.slice(0, 20)));
  }

  /** "12/4/2026 4:15:12 PM" or "12/4/26, 3:42 PM" -> "2026-12-04 16:15". */
  function stamp(t) {
    const m = String(t).replace(/ /g, " ").match(/(\d{1,2})\/(\d{1,2})\/(\d{2,4}),?\s+(\d{1,2}):(\d{2})(?::\d{2})?\s*(AM|PM)/);
    if (!m) return "";
    let y = Number(m[3]); if (y < 100) y += 2000;
    const h = Number(m[4]) % 12 + (m[6] === "PM" ? 12 : 0);
    return y + "-" + pad(m[1]) + "-" + pad(m[2]) + " " + pad(h) + ":" + m[5];
  }

  /** "n-" and the name in plain lower case: the person key when an export's Id column holds names. */
  function nameKey(name) {
    let t = name.normalize("NFKD").replace(/[^\x00-\x7f]/g, "").toLowerCase().replace(/[’'.]/g, "");
    return ("n-" + t.replace(/[^a-z0-9]+/g, "-").replace(/^-+|-+$/g, "")).slice(0, 80);
  }

  async function detect(file) {
    const name = file.name.toLowerCase();
    if (name.endsWith(".pdf")) return "roster";
    if (name.endsWith(".csv")) { await careTable(file); return "care"; }
    if (!/\.(xlsx|xlsm)$/.test(name)) throw new Error("Host Team Hub reads Rock’s roster PDF, .xlsx exports and Tableau’s Span of Care .csv. This is none of them: " + file.name);
    const keys = new Set((await sheet(file.bytes, file.name)).head);
    const has = list => list.every(k => keys.has(k));
    if (has(["connectionrequestid", "requestorpersonid", "connectorname"])) return "care";
    if (has(["servingcampus", "preferredschedule", "groupid"])) return "members";
    if (has(["attendedservices", "groupid"])) return "attendance";
    if (has(["rmspersonid", "dayoflastservedate", "experiencetime"])) return "checkins";
    if (has(["rmspersonid", "expirationdate"])) return "bgc";
    throw new Error("This spreadsheet isn’t one of the exports Host Team Hub knows (serving roster, attendance, background check list, Tableau weekly check-ins, Tableau Span of Care): " + file.name);
  }

  async function readMembers(file) {
    const { body, top } = await sheet(file.bytes, file.name);
    let exported = "";
    top.forEach(r => r.forEach(c => { if (c && c.t === "s" && c.v.startsWith("Exported on")) exported = stamp(c.v); }));
    // Rock's Id here is normally a short code per person. Some exports put the person's name in that column instead;
    // then people are keyed by their name.
    const byName = body.some(d => s(d.id) && (s(d.id).includes(" ") || s(d.id) === s(d.name)));
    const rows = body.filter(d => s(d.id)).map(d => ({
      key: byName ? nameKey(s(d.name) || s(d.id)) : s(d.id), name: s(d.name), servingCampus: s(d.servingcampus),
      groupId: s(d.groupid), group: s(d.group), role: s(d.role), schedule: s(d.preferredschedule), lastAttended: ymd(d.lastattendeddate)
    }));
    const facts = { rows: rows.length, people: new Set(rows.map(r => r.key)).size,
      "keyed by": byName ? "name (this export’s Id column holds names)" : "Rock’s Id",
      campuses: [...new Set(rows.map(r => r.servingCampus))].sort(), groups: mostCommon(rows.map(r => r.group)) };
    return { kind: "members", rows, weekend: null, exported: exported || localStamp(file.modified), source: {}, facts };
  }

  async function readAttendance(file) {
    const { body } = await sheet(file.bytes, file.name);
    const rows = body.filter(d => s(d.id)).map(d => {
      const dates = Math.trunc(Number(s(d.attendeddates) || 0)) || 0;
      return { personId: s(d.id).split(".")[0], name: s(d.name), groupId: s(d.groupid).split(".")[0],
        group: s(d.group).replace("Host Team > ", ""), schedules: s(d.schedules).split(",").map(x => x.trim()).filter(Boolean), dates };
    });
    const facts = { rows: rows.length, people: new Set(rows.map(r => r.personId)).size,
      "most days one person checked in": Math.max(0, ...rows.map(r => r.dates)), groups: mostCommon(rows.map(r => r.group)) };
    return { kind: "attendance", rows, weekend: null, exported: localStamp(file.modified), source: {}, facts };
  }

  async function readBgc(file) {
    const { body } = await sheet(file.bytes, file.name);
    const rows = body.filter(d => s(d.rmspersonid).split(".")[0]).map(d => ({
      personId: s(d.rmspersonid).split(".")[0], name: s(d.fullname), campus: s(d.campus), expires: ymd(d.expirationdate) }));
    const today = todayIso();
    const facts = { rows: rows.length, overdue: rows.filter(r => r.expires && r.expires < today).length,
      campuses: [...new Set(rows.map(r => r.campus))].sort() };
    return { kind: "bgc", rows, weekend: null, exported: localStamp(file.modified), source: {}, facts };
  }

  /**
   * Tableau's Volunteer Weekly Checkins crosstab. A person's fields are written only on their first line and a team
   * only on its first service, so those carry down. Each service shows up as two lines; the first (Min. Number of
   * Records blank) holds the service and, in "Rank 1", how many times they checked in there. The weekly grid comes out
   * empty, so the dates covered are read from its column headings (the Sundays of each week).
   */
  async function readCheckins(file) {
    const raw = (await cells(file.bytes))[0] || [];
    const weeks = [];
    Array.from(raw, c => s(c)).forEach(h => { const m = h.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2})$/); if (m) weeks.push(new Date(Date.UTC(2000 + Number(m[3]), Number(m[1]) - 1, Number(m[2])))); });
    if (!weeks.length) throw new Error("Couldn’t find the week columns in " + file.name);
    const { body } = await sheet(file.bytes, file.name);
    const rows = [];
    let cur = null;
    body.forEach(d => {
      if (s(d.rmspersonid)) cur = { personId: s(d.rmspersonid).split(".")[0], name: s(d.fullname), lastServed: ymd(d.dayoflastservedate), campus: s(d.campus), team: "", day: "" };
      if (!cur) return;
      if (s(d.activityname)) cur.team = s(d.activityname);
      if (s(d.day)) cur.day = DAY[s(d.day).toLowerCase().slice(0, 3)] || s(d.day);
      const time = s(d.experiencetime);
      if (!time || s(d.minnumberofrecords)) return;
      const n = Math.trunc(Number(s(d.rank1) || 0)) || 0;
      rows.push({ personId: cur.personId, name: cur.name, lastServed: cur.lastServed, campus: s(d.campus) || cur.campus,
        team: cur.team, service: (cur.day + " " + time).trim(), count: n });
    });
    const today = Date.parse(todayIso()), last = {};
    rows.forEach(r => { last[r.personId] = r.lastServed; });
    const ages = Object.values(last).filter(Boolean).map(v => { const days = Math.round((today - Date.parse(v)) / 86400000); return days <= 30 ? "last 30 days" : days <= 90 ? "31 to 90 days" : "over 90 days"; });
    const facts = { rows: rows.length, people: Object.keys(last).length, campuses: [...new Set(rows.map(r => r.campus))].sort(),
      "last served": count(ages), "check-ins": rows.reduce((t, r) => t + r.count, 0), teams: mostCommon(rows.map(r => r.team)) };
    const lastWeek = new Date(weeks[weeks.length - 1].getTime() + 6 * 86400000);
    return { kind: "checkins", rows, weekend: null, range: { from: isoDay(weeks[0]), to: isoDay(lastWeek) }, exported: localStamp(file.modified), source: {}, facts };
  }

  // ---------- the roster PDF ----------

  const mul = (a, b) => [a[0] * b[0] + a[1] * b[2], a[0] * b[1] + a[1] * b[3], a[2] * b[0] + a[3] * b[2], a[2] * b[1] + a[3] * b[3],
    a[4] * b[0] + a[5] * b[2] + b[4], a[4] * b[1] + a[5] * b[3] + b[5]];
  const hex = v => typeof v === "string" ? v.replace("#", "").toLowerCase() : Array.isArray(v) || ArrayBuffer.isView(v) ? Array.from(v).slice(0, 3).map(x => pad(Math.round(x).toString(16))).join("") : "000000";

  /**
   * The page's text as spans: [top, x, size, color, font, italic, text], in the page's top-left coordinates, like
   * PyMuPDF's spans. Walks pdf.js's drawing operations, keeping track of where each run of text lands, which font
   * draws it and its fill color (the roster's status lives in color and font, not in the words).
   */
  async function spans(page, pdfjs) {
    const O = pdfjs.OPS, ops = await page.getOperatorList(), H = page.view[3];
    const fonts = {}, chunks = [], stack = [];
    let g = { ctm: [1, 0, 0, 1, 0, 0], fill: "000000", font: null, size: 1, cs: 0, ws: 0, hs: 1, rise: 0, lead: 0 };
    let tm = [1, 0, 0, 1, 0, 0], tlm = tm;
    const fontOf = id => {
      if (!fonts[id]) { const f = page.commonObjs.has(id) ? page.commonObjs.get(id) : {}; fonts[id] = { name: String(f.name || "").replace(/^[A-Z]{6}\+/, ""), ascent: f.ascent || 0.9, fm: (f.fontMatrix || [0.001])[0] }; }
      return fonts[id];
    };
    const move = (tx, ty) => { tlm = mul([1, 0, 0, 1, tx, ty], tlm); tm = tlm; };
    for (let i = 0; i < ops.fnArray.length; i++) {
      const fn = ops.fnArray[i], a = ops.argsArray[i];
      if (fn === O.save) stack.push({ ...g });
      else if (fn === O.restore) { if (stack.length) g = stack.pop(); }
      else if (fn === O.transform) g.ctm = mul(Array.from(a), g.ctm);
      else if (fn === O.paintFormXObjectBegin) { stack.push({ ...g }); if (a[0]) g.ctm = mul(Array.from(a[0]), g.ctm); }
      else if (fn === O.paintFormXObjectEnd) { if (stack.length) g = stack.pop(); }
      else if (fn === O.beginText) { tm = tlm = [1, 0, 0, 1, 0, 0]; }
      else if (fn === O.setTextMatrix) { tm = tlm = Array.from(a.length === 1 ? a[0] : a); }
      else if (fn === O.moveText) move(a[0], a[1]);
      else if (fn === O.setLeadingMoveText) { g.lead = -a[1]; move(a[0], a[1]); }
      else if (fn === O.nextLine) move(0, -g.lead);
      else if (fn === O.setLeading) g.lead = a[0];
      else if (fn === O.setFont) { g.font = a[0]; g.size = a[1]; }
      else if (fn === O.setCharSpacing) g.cs = a[0];
      else if (fn === O.setWordSpacing) g.ws = a[0];
      else if (fn === O.setHScale) g.hs = a[0] / 100;
      else if (fn === O.setTextRise) g.rise = a[0];
      else if (fn === O.setFillRGBColor) g.fill = hex(a.length === 1 ? a[0] : a);
      else if (fn === O.setFillGray) g.fill = hex([a[0] * 255, a[0] * 255, a[0] * 255]);
      else if (fn === O.showText || fn === O.showSpacedText) {
        const f = fontOf(g.font), m = mul(tm, g.ctm);
        const scale = Math.hypot(m[2], m[3]) || 1, size = g.size * scale;
        const start = mul([1, 0, 0, 1, 0, g.rise], m);
        let tx = 0, t = "";
        for (const gl of a[0]) {
          if (typeof gl === "number") { tx -= gl / 1000 * g.size; continue; }
          t += gl.unicode || "";
          tx += (gl.width || 0) * f.fm * g.size + g.cs + (gl.isSpace ? g.ws : 0);
        }
        tx *= g.hs;
        const end = mul([1, 0, 0, 1, tx, g.rise], m);
        tm = mul([1, 0, 0, 1, tx, 0], tm);
        const base = H - start[5];
        chunks.push({ base, top: base - f.ascent * size, x0: start[4], x1: end[4], size, color: g.fill, font: f.name, italic: /italic|oblique/i.test(f.name), text: t });
      }
    }
    // Runs that touch, in the same font and color on the same baseline, are one span (PyMuPDF does the same). The font
    // is compared by name without its subset prefix ("AAAAAB+"): Chrome draws a time's colon from a second copy.
    // Chrome's PDF draws a letter at a time and tucks kerned pairs ("Te") back into the one before, so runs may overlap a little.
    const out = [];
    for (const c of chunks) {
      const p = out[out.length - 1];
      if (p && p.font === c.font && p.color === c.color && Math.abs(p.base - c.base) < 0.5 && c.x0 - p.x1 > -0.25 * c.size && c.x0 - p.x1 < 0.3 * c.size) {
        p.text += (c.x0 - p.x1 > 0.15 * c.size && !/\s$/.test(p.text) && !/^\s/.test(c.text) ? " " : "") + c.text;
        p.x1 = c.x1;
      } else out.push({ ...c });
    }
    // Chrome's PDF maps the apostrophe to U+02BC; PyMuPDF reads the same glyph as U+2019, the usual curly one.
    return out.map(c => ({ top: Math.round(c.top), x: c.x0, size: c.size, color: c.color, font: c.font, italic: c.italic, text: c.text.replace(/\u02BC/g, "\u2019").trim() })).filter(c => c.text);
  }

  /** Spans in reading order, those within 2 px of one another as one line. */
  function lines(sp) {
    sp = sp.slice().sort((a, b) => a.top - b.top || a.x - b.x);
    const rows = new Map();
    sp.forEach(x => { if (!rows.has(x.top)) rows.set(x.top, []); rows.get(x.top).push(x); });
    const merged = [];
    for (const [y, list] of rows) {
      if (merged.length && y - merged[merged.length - 1][0] <= 2) merged[merged.length - 1][1].push(...list);
      else merged.push([y, list.slice()]);
    }
    merged.forEach(m => m[1].sort((a, b) => a.x - b.x));
    return merged;
  }

  function saturday(y, m, d) {
    let day = new Date(Date.UTC(y, m - 1, d));
    if (day.getUTCDay() === 0) day = new Date(day.getTime() - 86400000);
    if (day.getUTCDay() !== 6) throw new Error("The roster’s date " + isoDay(day) + " isn’t a weekend.");
    return isoDay(day);
  }

  /** The weekend, the export time and the roster's link and title, from the first page's header, title and footer. */
  function rosterMeta(sp) {
    // Text pieces in reading order, splitting a line where there's a wide gap (the print header has the time on the
    // left and the page title in the middle).
    const pieces = [];
    lines(sp).forEach(([, list]) => {
      let cur = null;
      list.forEach(x => { if (cur && x.x - cur.end < 20) { cur.t += " " + x.text; cur.end = x.x + x.text.length * x.size * 0.5; } else { cur = { t: x.text, end: x.x + x.text.length * x.size * 0.5 }; pieces.push(cur); } });
    });
    const L = pieces.map(p => p.t.replace(/ /g, " ").trim());
    const meta = { exported: "", url: "", title: "", weekend: null };
    const re = new RegExp("^(" + MONTHS.join("|") + ") (\\d{1,2})(?: & \\d{1,2})?, (\\d{4})$");
    L.slice(0, 30).forEach((x, i) => {
      if (!meta.exported && stamp(x)) meta.exported = stamp(x);
      const u = x.match(/https:\/\/\S*\/roster\/\S*/);
      if (!meta.url && u && x.startsWith("https://")) meta.url = u[0];
      const m = x.match(re);
      if (m && !meta.weekend) { meta.weekend = saturday(Number(m[3]), MONTHS.indexOf(m[1]) + 1, Number(m[2])); meta.title = i ? L[i - 1] : ""; }
    });
    if (!meta.weekend) { const m = meta.url.match(/(\d{4})-(\d{2})-(\d{2})\/?$/); if (m) meta.weekend = saturday(Number(m[1]), Number(m[2]), Number(m[3])); }
    return meta;
  }

  /** Status comes from how Rock draws each line: teal name and a check -> confirmed; red box -> declined; gray
   *  italic name -> absent (blackout); black name -> pending; box with no name -> open. */
  async function readRoster(file, pdfjs) {
    if (!pdfjs) throw new Error("The PDF reader didn’t load. Check your connection and try again.");
    const task = pdfjs.getDocument({ data: new Uint8Array(file.bytes), isEvalSupported: false, fontExtraProperties: true, verbosity: 0 });
    const doc = await task.promise;
    const out = [];
    let service = null, team = null, meta = null;
    for (let pn = 1; pn <= doc.numPages; pn++) {
      const page = await doc.getPage(pn), all = await spans(page, pdfjs);
      if (pn === 1) meta = rosterMeta(all);
      // Leave out the browser's print header (date and page title) and footer (the page's link and page number).
      // Safari and Chrome put them in different places, so the footer is found by its link.
      const foot = all.filter(x => x.text.startsWith("https://") && x.top > 600).map(x => x.top);
      const end = foot.length ? Math.min(...foot) - 2 : 760;
      const sp = all.filter(x => x.top > 22 && x.top < end);
      for (const [, ss] of lines(sp)) {
        const txt = ss.filter(x => !x.font.includes("tabler")), icons = ss.filter(x => x.font.includes("tabler"));
        const left = txt.filter(x => x.x < 300), right = txt.filter(x => x.x >= 300);
        const lt = left.map(x => x.text).join(" ");
        if (SERV.test(lt)) { service = lt; team = null; continue; }
        if (lt === "Notes") continue;
        const box = icons.filter(x => BOX.includes(x.text) && x.x < 60);
        if (!box.length) {
          if (left.length && !right.length && /^\(.*\)$/.test(lt) && out.length) out[out.length - 1].student = true;   // a grade line under a student's name
          else if (left.length && !right.length) { if (team && team.endsWith("Leader") && lt === "Middle School") team += " " + lt; else team = lt; }
          else if (right.length && out.length && !left.length) out[out.length - 1].note = ((out[out.length - 1].note || "") + " " + right.map(x => x.text).join(" ")).trim();
          continue;
        }
        const nameSp = left.filter(x => x.x >= 55);
        // A student's grade follows the name in parentheses: its own span from Safari, part of the name's from Chrome.
        const whole = nameSp.map(x => x.text).join(" ").trim().match(/^(.*?)\s*(\(.*)?$/);
        const name = whole[1].trim(), grade = (whole[2] || "").replace(/^[()\s]+|[()\s]+$/g, "");
        const status = !name ? "open" : icons.some(x => x.text === CHECK) ? "confirmed" : box[0].color === DECLINED ? "declined" : nameSp.some(x => x.italic) || box[0].color === ABSENT ? "absent" : "pending";
        out.push({ service, team, name: name || null, student: !!grade, status, note: right.map(x => x.text).join(" ") });
      }
    }
    const facts = { rows: out.length, pages: doc.numPages, services: count(out.map(r => r.service)), statuses: count(out.map(r => r.status)),
      teams: new Set(out.map(r => r.team)).size, students: out.filter(r => r.student).length };
    await task.destroy();
    return { kind: "roster", rows: out, weekend: meta.weekend, exported: meta.exported || localStamp(file.modified),
      source: { title: meta.title, url: meta.url }, facts };
  }

  // ---------- Tableau's Span of Care ----------

  const CARE_STATUSES = ["Far Overdue", "Overdue", "Approaching Overdue", "In Process", "Completed"];

  /** One CSV line as cells, the way Python's csv module reads it: a quote opens a field only at its start, "" is a quote. */
  function csvLine(line, delim) {
    const out = [];
    let i = 0, cur = "", quoted = false, start = true;
    for (; i < line.length; i++) {
      const ch = line[i];
      if (quoted) {
        if (ch === "\"" && line[i + 1] === "\"") { cur += "\""; i++; }
        else if (ch === "\"") quoted = false;
        else cur += ch;
      } else if (ch === "\"" && start) { quoted = true; start = false; }
      else if (ch === delim) { out.push(cur); cur = ""; start = true; }
      else { cur += ch; start = false; }
    }
    out.push(cur);
    return out;
  }

  /**
   * { head (normalized), body (rows of cells) } of the Span of Care crosstab, from its .csv or .xlsx, as
   * tools/rock_exports._care_table. Tableau's CSV is UTF-16 and tab separated, with a pivot label line above the
   * header, so the header is the first line with Connection Request Id. The status is the last column.
   */
  async function careTable(file) {
    let lines;
    if (/\.(xlsx|xlsm)$/i.test(file.name)) lines = await cells(file.bytes);
    else {
      const u8 = new Uint8Array(file.bytes);
      const text = u8[0] === 0xff && u8[1] === 0xfe ? new TextDecoder("utf-16le").decode(u8.subarray(2))
        : u8[0] === 0xfe && u8[1] === 0xff ? new TextDecoder("utf-16be").decode(u8.subarray(2))
        : new TextDecoder("utf-8").decode(u8).replace(/^\ufeff/, "");
      const raw = text.split(/\r\n|\r|\n/);
      if (raw.length && raw[raw.length - 1] === "") raw.pop();
      const delim = raw.slice(0, 5).some(x => x.includes("\t")) ? "\t" : ",";
      lines = raw.map(l => csvLine(l, delim).map(v => ({ t: "s", v })));
    }
    for (let i = 0; i < Math.min(10, lines.length); i++) {
      const head = Array.from(lines[i] || [], c => norm(c ? c.v : ""));
      if (head.includes("connectionrequestid")) {
        while (head.length && !head[head.length - 1]) head.pop();
        return { head, body: lines.slice(i + 1).filter(r => Array.from(r || [], c => s(c)).some(Boolean)) };
      }
    }
    throw new Error("Couldn’t find the Connection Request Id header in " + file.name);
  }

  /** Each Span of Care card: {requestId, personId, name, connector, followUp, status, campus}. Nothing else is read. */
  async function readCare(file) {
    const { head, body } = await careTable(file);
    const need = ["connectionrequestid", "requestorpersonid", "requestorname", "connectorname", "followuptimestamp"];
    const miss = need.filter(h => !head.includes(h));
    if (miss.length) throw new Error("The Span of Care file is missing " + miss.join(", ") + ": " + file.name);
    const col = {};
    need.concat(["campuscode"]).forEach(h => { if (head.includes(h)) col[h] = head.indexOf(h); });
    const last = head.length - 1, cell = (r, j) => (j === undefined ? "" : s(r[j]));
    const rows = [];
    body.forEach(r => {
      const rid = cell(r, col.connectionrequestid).split(".")[0];
      if (!rid) return;
      const status = cell(r, last);
      if (!CARE_STATUSES.includes(status)) throw new Error("Row " + (rows.length + 1) + " of the Span of Care file has the status " + JSON.stringify(status.slice(0, 20)) + ", not one of " + CARE_STATUSES.join(", ") + ". Download the crosstab of the People sheet.");
      rows.push({ requestId: rid, personId: cell(r, col.requestorpersonid).split(".")[0], name: cell(r, col.requestorname),
        connector: cell(r, col.connectorname), followUp: ymd(r[col.followuptimestamp] || null), status, campus: cell(r, col.campuscode) });
    });
    const people = count(rows.map(r => r.personId)), status = {};
    CARE_STATUSES.forEach(k => { const n = rows.filter(r => r.status === k).length; if (n) status[k] = n; });
    const facts = { rows: rows.length, people: Object.keys(people).length, "people with two or more cards": Object.values(people).filter(n => n > 1).length,
      connectors: new Set(rows.map(r => r.connector).filter(Boolean)).size, campuses: [...new Set(rows.map(r => r.campus))].sort(), status };
    return { kind: "care", rows, weekend: null, exported: localStamp(file.modified), source: {}, facts };
  }

  // ---------- reading a file ----------

  /**
   * file: { name, bytes (ArrayBuffer), modified (ms) }. opts.pdfjs: pdf.js, for a roster PDF. opts.weekend: the
   * Saturday a one-weekend attendance export is for.
   */
  async function read(file, opts = {}) {
    const kind = opts.kind || await detect(file);
    const out = await { roster: f => readRoster(f, opts.pdfjs), members: readMembers, attendance: readAttendance, bgc: readBgc, checkins: readCheckins, care: readCare }[kind](file);
    if (kind === "attendance") out.weekend = opts.weekend || null;
    else if (opts.weekend && out.weekend && opts.weekend !== out.weekend) throw new Error("The file is for the weekend of " + out.weekend + ", not " + opts.weekend + ".");
    return out;
  }

  /** The dates a long attendance report covers, from months in its file name (AttendanceDec25-Dec26.xlsx), ending no
   *  later than the day it was exported; null when the name doesn't say. As tools/wt_import.attendance_range. */
  function attendanceRange(name, exported) {
    const m = name.match(/([A-Za-z]{3})(\d{2})\s*-\s*([A-Za-z]{3})(\d{2})/);
    if (!m || ABBR.indexOf(m[1].toLowerCase()) < 0 || ABBR.indexOf(m[3].toLowerCase()) < 0) return null;
    const from = "20" + m[2] + "-" + pad(ABBR.indexOf(m[1].toLowerCase()) + 1) + "-01";
    const y = 2000 + Number(m[4]), mo = ABBR.indexOf(m[3].toLowerCase()) + 1;
    let to = y + "-" + pad(mo) + "-" + pad(new Date(Date.UTC(y, mo, 0)).getUTCDate());
    if (exported && exported.slice(0, 10) < to) to = exported.slice(0, 10);
    return { from, to };
  }

  const ORDER = { members: 0, roster: 1, attendance: 2, checkins: 3, bgc: 4, care: 5 };
  const LABEL = { members: "Serving roster", roster: "Schedule roster", attendance: "Attendance", bgc: "Background check list", checkins: "Tableau weekly check-ins", care: "Tableau Span of Care" };
  const R = { read, detect, attendanceRange, nameKey, ORDER, LABEL, _cells: cells };
  if (typeof module !== "undefined" && module.exports) module.exports = R; else root.RockReaders = R;
})(typeof globalThis !== "undefined" ? globalThis : this);
