/*
 * Open Items engine: turns raw worksheet values into requests, and works out
 * what's new compared with the last-reviewed snapshot. No Excel / DOM code here,
 * so the same logic can be tested outside Excel.
 */
const OI = (() => {
  const HEADER_KEYWORDS = ["fund", "portfolio", "request description", "sl.no", "query",
    "status", "comment", "area"];

  // Who is who. Names come from the add-in's settings (manifest URL), not from this code.
  const cfg = { auditor: "Auditor", client: "Client" };
  let AUD_RE, CLI_RE, CLI_LABEL;
  const reEsc = (t) => t.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  function configure(o = {}) {
    if (o.auditor) cfg.auditor = o.auditor;
    if (o.client) cfg.client = o.client;
    const aud = [cfg.auditor, "auditor"];
    const cli = [cfg.client, ...(o.clientAlt ? String(o.clientAlt).split(",") : []), "client"];
    const alt = (list) => [...new Set(list.map((t) => t.trim().toLowerCase()).filter(Boolean))].map(reEsc).join("|");
    AUD_RE = new RegExp(`\\b(${alt(aud)})\\b`, "i");
    CLI_RE = new RegExp(`\\b(${alt(cli)})\\b`, "i");
    CLI_LABEL = new RegExp(`^(${alt(cli)})( comments?| response)?$`, "i");
  }
  configure();

  // ---------- cell cleaning ----------
  function isDateFormat(fmt) {
    if (!fmt || typeof fmt !== "string" || /general/i.test(fmt)) return false;
    const f = fmt.replace(/"[^"]*"/g, "").replace(/\[[^\]]*\]/g, "");
    return /[dy]/i.test(f) || /m{3,}/i.test(f);
  }

  function serialToISO(n) {
    const ms = Math.round((n - 25569) * 86400000);
    return new Date(ms).toISOString().slice(0, 10);
  }

  function clean(v, fmt) {
    if (v === null || v === undefined || v === "") return "";
    if (typeof v === "number") {
      if (isDateFormat(fmt) && v > 20000 && v < 80000) return serialToISO(v);
      return Number.isInteger(v) ? String(v) : String(Math.round(v * 100) / 100);
    }
    if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
    return String(v).replace(/ /g, " ").replace(/[ \t]+/g, " ")
      .replace(/\s*\n\s*/g, "\n").trim();
  }

  // ---------- column / header classification ----------
  function columnSide(header) {
    const h = (header || "").toLowerCase();
    if (!h || h.startsWith("col ")) return "other";
    if (h.includes("status")) return "status";
    if (AUD_RE.test(h) || h.includes("query") || h.includes("follow") || h.startsWith("please provide")) return "auditor";
    if (CLI_RE.test(h)) return "client";
    if (h.includes("comment")) return "other";
    return "identity";
  }

  function isHeaderRow(values) {
    const texts = values.filter((v) => v && !/^[\d.,\- ]+$/.test(v));
    if (texts.length < 3) return false;
    const short = texts.filter((t) => t.length <= 40);
    if (short.length < texts.length - 1) return false;
    const hits = short.filter((t) => HEADER_KEYWORDS.some((k) => t.toLowerCase().includes(k))).length;
    return hits >= 2;
  }


  function colLetter(i) {
    let s = "";
    i += 1;
    while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); }
    return s;
  }

  function hash(str) { // cyrb53
    let h1 = 0xdeadbeef, h2 = 0x41c6ce57;
    for (let i = 0; i < str.length; i++) {
      const ch = str.charCodeAt(i);
      h1 = Math.imul(h1 ^ ch, 2654435761); h2 = Math.imul(h2 ^ ch, 1597334677);
    }
    h1 = Math.imul(h1 ^ (h1 >>> 16), 2246822507) ^ Math.imul(h2 ^ (h2 >>> 13), 3266489909);
    h2 = Math.imul(h2 ^ (h2 >>> 16), 2246822507) ^ Math.imul(h1 ^ (h1 >>> 13), 3266489909);
    return "k" + (4294967296 * (2097151 & h2) + (h1 >>> 0)).toString(36);
  }

  /**
   * sheet = { name, startRow (1-based), startCol (0-based), values [[...]], formats [[...]] }
   * returns { key: { row, cells: {header: text}, hdr: {header: absColIndex} } }
   */
  function parseSheet(sheet) {
    const headers = {}; // absCol -> header
    let lastFund = "";
    const records = {};
    const seen = {};
    sheet.values.forEach((rawRow, r) => {
      const row = sheet.startRow + r;
      const values = rawRow.map((v, c) => clean(v, sheet.formats && sheet.formats[r] && sheet.formats[r][c]));
      const filled = values.map((v, c) => [c, v]).filter(([, v]) => v);
      if (!filled.length) return;
      if (isHeaderRow(values)) {
        filled.forEach(([c, v]) => { headers[sheet.startCol + c] = v; });
        return;
      }
      if (filled.length <= 3 && filled.some(([, v]) => CLI_LABEL.test(v))) {
        filled.forEach(([c, v]) => { if (CLI_LABEL.test(v)) headers[sheet.startCol + c] = v; });
        return;
      }
      if (filled.length < 2 || !Object.keys(headers).length) return;

      const cells = {};
      filled.forEach(([c, v]) => {
        const abs = sheet.startCol + c;
        cells[headers[abs] || `Col ${colLetter(abs)}`] = v;
      });
      const hdr = {};
      Object.entries(headers).forEach(([abs, h]) => { hdr[h] = Number(abs); });
      filled.forEach(([c]) => {
        const abs = sheet.startCol + c;
        if (!headers[abs]) hdr[`Col ${colLetter(abs)}`] = abs;
      });

      const fundHdr = Object.values(headers).find((h) => h.toLowerCase().trim() === "fund");
      if (fundHdr) {
        if (cells[fundHdr]) lastFund = cells[fundHdr];
        else if (lastFund) cells[fundHdr] = lastFund;
      }
      const slHdr = Object.keys(cells).find((h) => ["sl.no", "slno", "no.", "#"].includes(h.toLowerCase().replace(/\s/g, "")));
      let key;
      if (slHdr) key = "#" + cells[slHdr];
      else {
        const ident = Object.entries(cells).filter(([h]) => columnSide(h) === "identity").map(([h, v]) => `${h}=${v}`);
        key = hash(ident.length ? ident.join("|") : Object.entries(cells).map(([h, v]) => `${h}=${v}`).join("|"));
      }
      const n = seen[key] || 0;
      seen[key] = n + 1;
      if (n) key = `${key}~${n}`;
      records[key] = { row, cells, hdr };
    });
    return records;
  }

  function parseWorkbook(sheets) {
    const out = {};
    sheets.forEach((s) => { out[s.name] = parseSheet(s); });
    return out;
  }

  // ---------- describing items ----------
  function pick(cells, ...wants) {
    for (const w of wants) for (const [h, v] of Object.entries(cells)) if (h.toLowerCase().includes(w)) return v;
    return "";
  }

  function describe(rec) {
    const c = rec.cells;
    return {
      fund: pick(c, "fund"), area: pick(c, "area"), subject: pick(c, "portfolio company", "portfolio"),
      description: pick(c, "request description", "query", "please provide", "support request", "description"),
      date: pick(c, "date"), status: pick(c, "status"),
    };
  }

  function fmtNum(v) {
    const f = Number(String(v).replace(/,/g, ""));
    return Number.isFinite(f) ? Math.round(f).toLocaleString("en-US") : v;
  }

  function sampleTitle(cells) {
    const parts = [];
    for (const [h, v] of Object.entries(cells)) {
      const hl = h.toLowerCase();
      if (columnSide(h) !== "identity" || ["", "-", "0"].includes(v)) continue;
      if (["fund", "portfolio", "date"].some((k) => hl.includes(k))) continue;
      if (hl.includes("share")) parts.push(`${fmtNum(v)} sh`);
      else if (hl.includes("cost") || hl.includes("proceeds")) parts.push(`${hl.trim().split(/\s+/)[0]} $${fmtNum(v)}`);
      else if (!parts.includes(v)) parts.push(v);
    }
    return parts.join(" · ");
  }

  function sideText(cells, sides) {
    const e = Object.entries(cells).filter(([h]) => sides.includes(columnSide(h)));
    if (e.length === 1) return e[0][1];
    return e.map(([h, v]) => (h.length <= 40 ? `${h}: ${v}` : v)).join("\n");
  }

  /** Build the list the UI shows, with what changed versus the snapshot. */
  function buildItems(current, snap) {
    const items = [];
    for (const [sheet, recs] of Object.entries(current)) {
      const snapSheet = snap ? snap[sheet] : undefined;
      for (const [key, rec] of Object.entries(recs)) {
        const c = rec.cells;
        const d = describe(rec);
        let change = null;
        if (snap && snapSheet === undefined) change = { type: "new_tab", details: [] };
        else if (snap && !snapSheet[key]) change = { type: "new_row", details: [] };
        else if (snap) {
          const prev = snapSheet[key].cells;
          const details = [];
          for (const h of new Set([...Object.keys(c), ...Object.keys(prev)])) {
            const a = prev[h] || "", b = c[h] || "";
            if (a === b) continue;
            let side = columnSide(h);
            if (side === "identity" && key.startsWith("#")) side = "auditor";
            details.push({ column: h, before: a, after: b, side });
          }
          if (details.length) {
            const sides = new Set(details.map((x) => x.side));
            const t = sides.has("auditor") ? "auditor" : sides.has("status") ? "status"
              : (sides.has("client") || sides.has("other")) ? "client" : "edit";
            change = { type: t, details };
          }
        }
        const audPlain = Object.entries(c).filter(([h]) => columnSide(h) === "auditor").map(([, v]) => v).join(" / ");
        const status = d.status;
        let state;
        if (status) {
          const s = status.toLowerCase();
          state = s.includes("closed") ? "closed" : (s.includes("review") || s.includes("addressed")) ? "review" : "open";
        } else state = audPlain ? "open" : "none";
        // Columns a reply can be written to: client-side first, never auditor columns
        const targets = Object.keys(rec.hdr).filter((h) => columnSide(h) === "client")
          .concat(Object.keys(rec.hdr).filter((h) => columnSide(h) === "other"));
        items.push({
          id: `${sheet}::${key}`, sheet, key, row: rec.row,
          fund: d.fund, topic: d.area || d.subject,
          title: d.description || audPlain || sampleTitle(c) || d.subject || "",
          date: d.date ? d.date.slice(0, 10) : "", status, state,
          aud: sideText(c, ["auditor"]), cli: sideText(c, ["client"]),
          cells: Object.entries(c), targets, change,
          reqText: !!(d.description || audPlain), // a real request, not just security details
        });
      }
    }
    return items;
  }

  function removedCount(current, snap) {
    if (!snap) return 0;
    let n = 0;
    for (const [s, recs] of Object.entries(snap)) for (const k of Object.keys(recs)) if (!(current[s] && current[s][k])) n++;
    return n;
  }

  /**
   * The item's most recent date, as YYYY-MM-DD, for sorting: the later of its Date column and the
   * dates the auditor starts comment lines with ("11/19 - Please provide…"). Dates mentioned inside
   * the text ("dated 12/16/2022") don't count. "" when it has none.
   */
  function latestDate(i, today = new Date()) {
    let best = /^\d{4}-\d{2}-\d{2}$/.test(i.date) ? i.date : "";
    const re = /^[ \t]*(\d{1,2})\/(\d{1,2})(?:\/(\d{2,4}))?(?![\d/])/gm;
    let m;
    while ((m = re.exec(i.aud || ""))) {
      const mo = Number(m[1]), da = Number(m[2]);
      if (mo < 1 || mo > 12 || da < 1 || da > 31) continue;
      let y = m[3] ? Number(m[3].length === 2 ? "20" + m[3] : m[3]) : today.getFullYear();
      if (!m[3] && new Date(y, mo - 1, da) > today) y--;
      const iso = `${y}-${String(mo).padStart(2, "0")}-${String(da).padStart(2, "0")}`;
      if (iso > best) best = iso;
    }
    return best;
  }

  /** Items whose request date or dated auditor comment falls within the last `days` days. */
  function recent(items, days, today = new Date()) {
    const since = new Date(today.getTime() - days * 86400000);
    const sinceISO = since.toISOString().slice(0, 10);
    return items.filter((i) => {
      if (/^\d{4}-\d{2}-\d{2}$/.test(i.date)) return i.date >= sinceISO;
      const m = i.aud.match(/(?<![\d/])(\d{1,2})\/(\d{1,2})(?:\/(\d{2,4}))?(?![\d/])/);
      if (!m) return false;
      let y = m[3] ? Number(m[3].length === 2 ? "20" + m[3] : m[3]) : today.getFullYear();
      let dt = new Date(y, Number(m[1]) - 1, Number(m[2]));
      if (!m[3] && dt > today) dt = new Date(y - 1, Number(m[1]) - 1, Number(m[2]));
      return dt >= since;
    });
  }

  function stamp(date = new Date()) {
    return `${cfg.client} ${date.getMonth() + 1}/${date.getDate()}: `;
  }

  function appendReply(existing, reply, date = new Date()) {
    const line = stamp(date) + reply.trim();
    return existing ? `${existing}\n${line}` : line;
  }

  return { cfg, configure, clean, columnSide, isHeaderRow, parseSheet, parseWorkbook, buildItems, removedCount,
    recent, latestDate, appendReply, stamp, colLetter, describe };
})();

if (typeof module !== "undefined") module.exports = OI;
