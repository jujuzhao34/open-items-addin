/* Open Items task pane UI. Uses window.Host (Excel or a test mock), OI (engine.js) and Suggest (suggest.js). */
(() => {
  const RECENT_DAYS = 14;
  const STATE_LABEL = { open: "Open", review: "Under review", closed: "Closed", none: "No status" };
  // Auditor / client names come from the manifest's URL settings.
  const PARAMS = new URLSearchParams(location.search);
  OI.configure({ auditor: PARAMS.get("auditor"), client: PARAMS.get("client"), clientAlt: PARAMS.get("clientAlt") });
  const AUD = OI.cfg.auditor, CLI = OI.cfg.client;
  const CHANGE = {
    new_tab: ["New tab", "b-new"], new_row: ["New request", "b-new"], auditor: [`${AUD} follow-up`, "b-new"],
    status: ["Status change", "b-fyi"], client: [`${CLI} comment changed`, "b-fyi"], edit: ["Edited", "b-fyi"],
  };

  const S = {
    view: "new", detail: null, q: "", stateFilter: "active",
    current: null, items: [], snap: null, reviewedAt: null, firstRun: false, removed: 0,
    drafts: {}, draftMeta: {}, targets: {}, posted: {}, confirming: null, batchConfirm: false,
    busy: false, dirty: false, loadedAt: null, aiBusy: new Set(), autoTried: new Set(),
    settings: { autoSuggest: true, ai: false, apiKey: "", notes: "" }, facts: {}, progress: null,
    deskScope: "new", deskContext: false, popout: null, fc: {},
  };

  const FC_STATUS = { todo: "To do", progress: "In progress", waiting: `Waiting on ${AUD}`, done: "Done" };
  const $ = (id) => document.getElementById(id);
  const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const linkify = (s) => esc(s).replace(/(https?:\/\/[^\s<]+)/g, '<a href="$1" target="_blank" rel="noopener">open link ↗</a>');
  const shortSheet = (s) => s.replace(/^(\d+)\.\s*/, "Tab $1 · ");
  const isRequest = (i) => i.change && ["new_tab", "new_row", "auditor"].includes(i.change.type);
  const fmtWhen = (iso) => iso ? new Date(iso).toLocaleString(undefined, { month: "short", day: "numeric", hour: "numeric", minute: "2-digit" }) : "";
  const hasDraft = (id) => !!(S.drafts[id] && S.drafts[id].trim());
  const refOf = (i) => Host.docKey() + "::" + i.id;

  // ---------- storage (kept on this computer, never in the workbook) ----------
  let storeKey = "oi.v1.default";
  const store = {
    get(name, dflt) { try { return JSON.parse(localStorage.getItem(`${storeKey}.${name}`)) ?? dflt; } catch (e) { return dflt; } },
    set(name, v) { localStorage.setItem(`${storeKey}.${name}`, JSON.stringify(v)); },
  };
  const SETTINGS_KEY = "oi.v1.settings"; // shared across workbooks
  function loadSettings() { try { Object.assign(S.settings, JSON.parse(localStorage.getItem(SETTINGS_KEY)) || {}); } catch (e) { /* defaults */ } }
  function saveSettings() { localStorage.setItem(SETTINGS_KEY, JSON.stringify(S.settings)); }
  const saveDrafts = () => { store.set("drafts", S.drafts); store.set("draftMeta", S.draftMeta); };
  const strip = (sheets) => {
    const out = {};
    for (const [s, recs] of Object.entries(sheets)) {
      out[s] = {};
      for (const [k, r] of Object.entries(recs)) out[s][k] = { row: r.row, cells: r.cells };
    }
    return out;
  };

  // ---------- loading ----------
  async function load({ quiet = false } = {}) {
    if (!quiet) setMeta("Reading workbook…");
    try {
      const raw = await Host.read();
      S.current = OI.parseWorkbook(raw);
      const saved = store.get("snapshot", null);
      if (!saved) {
        S.firstRun = true;
        S.snap = strip(S.current);
        S.reviewedAt = new Date().toISOString();
        store.set("snapshot", { sheets: S.snap, reviewedAt: S.reviewedAt });
      } else {
        S.snap = saved.sheets;
        S.reviewedAt = saved.reviewedAt;
      }
      S.items = OI.buildItems(S.current, S.snap);
      S.removed = OI.removedCount(S.current, S.snap);
      S.loadedAt = new Date().toISOString();
      S.dirty = false;
      if (S.detail && !S.items.find((i) => i.id === S.detail)) S.detail = null;
      // Learn past responses from whatever workbook is open (stays on this computer).
      Suggest.harvest(S.items, Host.docName(), Host.docKey(), CLI);
      banner("");
      render();
      sendPayload();
      if (S.settings.autoSuggest && !S.firstRun) autoSuggest();
    } catch (e) {
      banner(`Couldn't read the workbook: ${esc(e.message)}`, "err");
      setMeta("");
    }
  }

  function setMeta(t) { $("meta").textContent = t; }
  function banner(html, kind = "info", action) {
    $("banner").innerHTML = html ? `<div class="banner ${kind}"><span>${html}</span>${action || ""}</div>` : "";
  }

  // ---------- reviewing ----------
  function markReviewed(ids) {
    if (ids === null) S.snap = strip(S.current);
    else ids.forEach((id) => {
      const it = S.items.find((i) => i.id === id);
      const rec = S.current[it.sheet][it.key];
      (S.snap[it.sheet] = S.snap[it.sheet] || {})[it.key] = { row: rec.row, cells: rec.cells };
    });
    S.reviewedAt = new Date().toISOString();
    S.firstRun = false;
    store.set("snapshot", { sheets: S.snap, reviewedAt: S.reviewedAt });
    S.items = OI.buildItems(S.current, S.snap);
    S.removed = OI.removedCount(S.current, S.snap);
    render();
  }

  function markReviewedQuiet(id) {
    const it = S.items.find((i) => i.id === id);
    if (it && it.change) markReviewed([id]);
  }

  // ---------- suggestions ----------
  function setDraft(id, text, source) {
    S.drafts[id] = text;
    S.draftMeta[id] = { source, at: new Date().toISOString() };
    saveDrafts();
  }

  function bestLocal(i) {
    const top = Suggest.rank(i, { limit: 1, excludeRef: refOf(i), min: Suggest.STRONG })[0];
    return top ? top.a : null;
  }

  async function aiFill(i, { quiet = false } = {}) {
    S.aiBusy.add(i.id); render();
    try {
      const r = await Suggest.aiDraft({ ...i, ref: refOf(i) }, {
        apiKey: S.settings.apiKey, auditor: AUD, client: CLI, items: S.items, notes: S.settings.notes, facts: S.facts[i.id],
      });
      if (r.reply) {
        setDraft(i.id, r.reply, "ai");
        Object.assign(S.draftMeta[i.id], { todo: r.todo, questions: r.questions, confidence: r.confidence });
        saveDrafts();
      }
      return true;
    } catch (e) {
      if (!quiet) banner(esc(e.message), "err");
      return e.message;
    } finally {
      S.aiBusy.delete(i.id); render();
    }
  }

  /** Fill drafts for the given requests (skips ones that already have a draft). */
  async function suggestFor(items, { quiet = false } = {}) {
    const todo = items.filter((i) => i.targets.length && !hasDraft(i.id));
    let local = 0, ai = 0, failed = null, n = 0;
    for (const i of todo) {
      n++;
      if (S.settings.ai && S.settings.apiKey) {
        banner(`Drafting ${n} of ${todo.length} with Claude…`, "info");
        const r = await aiFill(i, { quiet: true });
        if (r === true) { ai++; continue; }
        failed = failed || r;
      }
      const t = bestLocal(i);
      if (t) { setDraft(i.id, t, "library"); local++; }
    }
    render();
    if (!quiet || ai || local) {
      n = ai + local;
      const msg = n ? `Drafted ${n} repl${n === 1 ? "y" : "ies"}${ai && local ? ` (${ai} by Claude, ${local} from past replies)` : ai ? " with Claude" : " from past replies"}. Review them in <b>Drafts</b> before posting.`
        : "No close matches in past replies for these requests. Open a request to see partial matches" + (S.settings.ai ? "." : ", or turn on AI drafts in Settings.");
      banner(msg + (failed ? ` AI problem: ${esc(failed)}` : ""), failed ? "warn" : "info");
    }
  }

  function autoSuggest() {
    const todo = S.items.filter((i) => isRequest(i) && !hasDraft(i.id) && !S.autoTried.has(i.id));
    todo.forEach((i) => S.autoTried.add(i.id));
    if (todo.length) suggestFor(todo, { quiet: true });
  }

  // ---------- posting replies ----------
  /** Post one draft. Re-reads the sheet first, refuses if the target cell changed. Throws on failure. */
  async function postOne(id) {
    const it = S.items.find((i) => i.id === id);
    const text = (S.drafts[id] || "").trim();
    if (!text) throw new Error("The draft is empty.");
    const target = S.targets[id] || it.targets[0];
    if (!target) throw new Error(`This tab has no ${CLI} comment column.`);
    const expected = S.current[it.sheet][it.key].cells[target] || "";
    const fresh = OI.parseSheet((await Host.read([it.sheet]))[0]);
    const rec = fresh[it.key];
    if (!rec) throw new Error("This request couldn't be found in the sheet any more. Refresh and try again.");
    const col = rec.hdr[target];
    if (col === undefined) throw new Error(`Column “${target}” wasn't found on this tab.`);
    const now = rec.cells[target] || "";
    if (now !== expected) throw new Error("Someone changed that cell since you loaded it. Refresh, check the latest text, then post again.");
    const newText = OI.appendReply(now, text);
    await Host.writeCell(it.sheet, rec.row, col, newText);
    const check = OI.parseSheet((await Host.read([it.sheet]))[0])[it.key];
    if (!check || (check.cells[target] || "") !== OI.clean(newText)) throw new Error("The reply was sent but couldn't be confirmed. Please check the cell in Excel.");

    const log = S.posted[id] || [];
    log.push({ at: new Date().toISOString(), text, column: target, row: rec.row, source: (S.draftMeta[id] || {}).source || "typed" });
    S.posted[id] = log; store.set("posted", S.posted);
    delete S.drafts[id]; delete S.draftMeta[id]; saveDrafts();
    Suggest.learn([{ q: it.title, a: text, fund: it.fund, topic: it.topic, src: "posted reply", ref: null }]);
    // Our own reply shouldn't show up as "new": update just that column in the snapshot
    if (S.snap[it.sheet] && S.snap[it.sheet][it.key]) {
      S.snap[it.sheet][it.key].cells[target] = check.cells[target];
      store.set("snapshot", { sheets: S.snap, reviewedAt: S.reviewedAt });
    }
    S.current[it.sheet][it.key] = check; // so the next post on this sheet compares against the new text
    return { it, row: rec.row };
  }

  async function post(id) {
    S.busy = true; render();
    try {
      const { it, row } = await postOne(id);
      S.confirming = null; S.busy = false;
      await load({ quiet: true });
      banner(`Reply posted to ${esc(shortSheet(it.sheet))}, row ${row}. AutoSave will sync it to SharePoint.`, "info");
    } catch (e) {
      S.busy = false; S.confirming = null;
      render();
      banner(esc(e.message), "err");
    }
  }

  async function postAll(ids) {
    S.busy = true; render();
    const failed = [];
    let ok = 0;
    for (const id of ids) {
      try { await postOne(id); ok++; } catch (e) {
        const it = S.items.find((i) => i.id === id);
        failed.push(`${shortSheet(it.sheet)}, row ${it.row}: ${e.message}`);
      }
    }
    S.busy = false; S.batchConfirm = false;
    await load({ quiet: true });
    if (failed.length) banner(`Posted ${ok} of ${ids.length}. Not posted:<br>• ${failed.map(esc).join("<br>• ")}`, "err");
    else banner(`Posted all ${ok} replies. AutoSave will sync them to SharePoint.`, "info");
  }

  // ---------- rendering ----------
  function draftIds() {
    return Object.keys(S.drafts).filter((k) => hasDraft(k) && S.items.find((i) => i.id === k && i.targets.length));
  }

  function render() {
    const newItems = S.items.filter((i) => i.change);
    const dIds = draftIds();
    $("n-new").textContent = S.firstRun ? "" : (newItems.length || "");
    $("n-all").textContent = S.items.length;
    $("n-drafts").textContent = dIds.length || "";
    $("n-desk").textContent = deskItems().length || "";
    document.querySelectorAll("#tabs button").forEach((b) => b.classList.toggle("on", b.dataset.view === S.view && !S.detail));
    $("settings").classList.toggle("on", S.view === "settings" && !S.detail);
    const notClosed = S.items.filter((i) => i.state !== "closed" && i.state !== "none").length;
    setMeta(`${Host.docName()} · reviewed ${fmtWhen(S.reviewedAt)} · ${notClosed} not closed`);

    const main = $("main");
    const scroll = window.scrollY;
    if (S.detail) main.innerHTML = renderDetail(S.items.find((i) => i.id === S.detail));
    else if (S.view === "new") main.innerHTML = renderNew(newItems);
    else if (S.view === "all") main.innerHTML = renderAll();
    else if (S.view === "settings") main.innerHTML = renderSettings();
    else if (S.view === "claude") main.innerHTML = renderDesk();
    else main.innerHTML = renderDrafts(dIds);
    window.scrollTo(0, scroll);
  }

  function badges(i) {
    let b = "";
    if (i.change) b += `<span class="badge ${CHANGE[i.change.type][1]}">${CHANGE[i.change.type][0]}</span>`;
    if (hasDraft(i.id)) {
      const src = (S.draftMeta[i.id] || {}).source;
      b += src === "ai" || src === "chrome" ? `<span class="badge b-draft">Claude draft</span>` : src === "library" ? `<span class="badge b-draft">Suggested</span>` : `<span class="badge b-draft">Draft</span>`;
    }
    if (S.aiBusy.has(i.id)) b += `<span class="badge b-fyi">Claude is drafting…</span>`;
    if (S.posted[i.id]) b += `<span class="badge b-posted">Replied</span>`;
    if (S.fc[i.id]) b += `<span class="badge fc-${S.fc[i.id]}">${esc(FC_STATUS[S.fc[i.id]])}</span>`;
    return b;
  }

  function who(i) {
    return `<span class="who">${esc(i.fund || "")}</span>${i.topic ? `<span>· ${esc(i.topic)}</span>` : ""}`;
  }

  function loc(i) {
    return `<button class="link loc" data-goto="${esc(i.id)}" title="Show this row in Excel">${esc(shortSheet(i.sheet))}, row ${i.row}</button>${i.date ? `<span class="loc">· ${esc(i.date)}</span>` : ""}`;
  }

  function diffBox(i) {
    if (!i.change || !i.change.details.length) return "";
    return `<div class="diff">${i.change.details.map((d) => {
      const short = (d.before + d.after).length < 60 && !/\n/.test(d.before + d.after);
      const before = d.before ? `<del>${esc(d.before)}</del>${short ? " → " : "\n"}` : "";
      return `<div><div class="col">${esc(d.column)}</div>${before}${linkify(d.after || "(cleared)")}</div>`;
    }).join("")}</div>`;
  }

  function renderNew(newItems) {
    let html = `<div class="toolbar"><button class="primary" data-popout>${S.popout ? "✦ Claude workspace is open" : "✦ Open Claude workspace"}</button><span class="sub grow">Claude in Chrome drafts replies there</span></div>`;
    if (S.firstRun) {
      const rec = OI.recent(S.items, RECENT_DAYS).sort((a, b) => (b.date || "").localeCompare(a.date || ""));
      html += `<div class="banner info" style="margin:0 0 10px">First time on this workbook, so the current state is saved as the starting point. From now on, anything ${esc(AUD)} adds will show up here.</div>`;
      html += `<div class="toolbar"><span class="sub grow">Requests from the last ${RECENT_DAYS} days (${rec.length})</span>
        ${rec.some((i) => i.targets.length && !hasDraft(i.id)) ? `<button data-suggest-recent>✦ ${S.settings.ai ? "Draft with Claude" : "Suggest replies"}</button>` : ""}</div>`;
      html += rec.map((i) => card(i, { review: false })).join("") || `<div class="empty">No requests dated in the last ${RECENT_DAYS} days.</div>`;
      return html;
    }
    if (!newItems.length) {
      return `<div class="empty"><div class="big">✓</div>Nothing new since you last reviewed.<div class="sub">${esc(fmtWhen(S.reviewedAt))}</div></div>` +
        (S.removed ? `<div class="sub" style="text-align:center">${S.removed} row(s) were removed from the sheet. <button class="link" data-ackall>Dismiss</button></div>` : "");
    }
    const reqs = newItems.filter(isRequest), fyi = newItems.filter((i) => !isRequest(i));
    const canSuggest = reqs.some((i) => i.targets.length && !hasDraft(i.id));
    html += `<div class="toolbar"><span class="sub grow">${reqs.length} new request${reqs.length === 1 ? "" : "s"} or follow-up${reqs.length === 1 ? "" : "s"}${fyi.length ? `, ${fyi.length} other update${fyi.length === 1 ? "" : "s"}` : ""}</span>
      <button class="primary" data-ackall>Mark all reviewed</button></div>`;
    if (canSuggest) html += `<div class="toolbar"><button data-suggest-new>✦ ${S.settings.ai ? "Draft replies with Claude" : "Suggest replies"} for new requests</button></div>`;
    html += reqs.map((i) => card(i, { review: true })).join("");
    if (fyi.length) html += `<div class="sub" style="margin:12px 0 6px">Other updates</div>` + fyi.map((i) => card(i, { review: true })).join("");
    return html;
  }

  function fcButtons(i) {
    return `<div class="fcrow" role="group" aria-label="${esc(CLI)} status">${Object.entries(FC_STATUS).map(([k, l]) =>
      `<button class="fcb ${S.fc[i.id] === k ? "on fc-" + k : ""}" data-fc="${esc(i.id)}" data-v="${k}">${esc(l)}</button>`).join("")}</div>`;
  }

  function card(i, { review }) {
    const showText = !(i.change && i.change.details.length && i.change.type !== "auditor");
    return `<div class="card">
      <div class="top">${badges(i)}${who(i)}</div>
      <div class="top">${loc(i)}</div>
      ${showText ? `<div class="text">${esc(i.title)}</div>` : ""}
      ${diffBox(i)}
      ${hasDraft(i.id) ? `<div class="draftline"><span class="col">Draft reply</span>${esc(S.drafts[i.id])}</div>` : ""}
      ${fcButtons(i)}
      <div class="foot">
        <button data-open="${esc(i.id)}">${hasDraft(i.id) ? "Review reply" : "Reply"}</button>
        <span class="grow"></span>
        ${review ? `<button class="link" data-ack="${esc(i.id)}">Mark reviewed</button>` : ""}
      </div></div>`;
  }

  function filteredAll() {
    const q = S.q.trim().toLowerCase();
    return S.items.filter((i) => {
      const f = S.stateFilter;
      if (f === "active" && (i.state === "closed" || i.state === "none")) return false;
      if (["open", "review", "closed"].includes(f) && i.state !== f) return false;
      if (f === "recent" && !OI.recent([i], RECENT_DAYS).length) return false;
      if (f.startsWith("fc:") && (f === "fc:none" ? !!S.fc[i.id] : S.fc[i.id] !== f.slice(3))) return false;
      if (q) {
        const hay = [i.fund, i.topic, i.title, i.status, i.sheet, S.drafts[i.id], ...i.cells.map((c) => c[1])].join(" ").toLowerCase();
        if (!q.split(/\s+/).every((w) => hay.includes(w))) return false;
      }
      return true;
    });
  }

  function renderAll() {
    const rows = filteredAll();
    const opt = (v, l) => `<option value="${v}" ${S.stateFilter === v ? "selected" : ""}>${l}</option>`;
    return `<div class="toolbar">
        <input type="search" id="q" placeholder="Search…" value="${esc(S.q)}">
        <select id="sf">${opt("active", "Not closed")}${opt("recent", `Last ${RECENT_DAYS} days`)}${opt("open", "Open")}${opt("review", "Under review")}${opt("closed", "Closed")}${opt("all", "Everything")}<option disabled>── Your status ──</option>${opt("fc:none", "No status yet")}${Object.entries(FC_STATUS).map(([k, l]) => opt("fc:" + k, l)).join("")}</select>
      </div>
      <div class="sub" style="margin-bottom:8px">${rows.length} item${rows.length === 1 ? "" : "s"}</div>
      <div id="list">${listHtml(rows)}</div>`;
  }

  function listHtml(rows) {
    return rows.map((i) => `<div class="card clickable" data-open="${esc(i.id)}">
        <div class="top">${badges(i)}<span class="badge s-${i.state}" title="${esc(i.status)}">${esc(i.status || STATE_LABEL[i.state])}</span></div>
        <div class="top">${who(i)}</div>
        <div class="text short">${esc(i.title)}</div>
        <div class="top" style="margin-top:4px">${loc(i)}</div></div>`).join("")
      || `<div class="empty">No items match.</div>`;
  }

  function renderDrafts(ids) {
    if (!ids.length) return `<div class="empty"><div class="big">✎</div>No drafts. Open any request and start typing a reply, or use <b>Suggest replies</b> on the New tab. Drafts are saved automatically until you post them.</div>`;
    const items = ids.map((id) => S.items.find((i) => i.id === id));
    if (S.batchConfirm) {
      return `<div class="confirm"><p><b>Post all ${items.length} replies to ${esc(AUD)}'s file?</b><br>Each one is added below the existing text in the ${esc(CLI)} column. Everyone with access to the file will see them.</p>
        ${items.map((i) => `<div class="preview" style="margin-top:6px"><div class="loc">${esc(i.fund || "")}${i.topic ? " · " + esc(i.topic) : ""} · ${esc(shortSheet(i.sheet))}, row ${i.row}</div><span class="add">${esc(OI.appendReply("", S.drafts[i.id]))}</span>${/\[[^\]]+\]/.test(S.drafts[i.id]) ? `<div style="color:var(--open);font-weight:600;margin-top:4px">Still has a [placeholder]</div>` : ""}</div>`).join("")}
        <div class="row-actions"><button class="primary" data-postall-confirm ${S.busy ? "disabled" : ""}>${S.busy ? "Posting…" : `Yes, post all ${items.length}`}</button>
        <button data-postall-cancel ${S.busy ? "disabled" : ""}>Cancel</button></div></div>`;
    }
    const suggested = items.filter((i) => ["ai", "library", "chrome"].includes((S.draftMeta[i.id] || {}).source)).length;
    return `<div class="toolbar"><span class="sub grow">Replies not posted yet${suggested ? ` · ${suggested} suggested, please check them` : ""}</span>
        <button class="primary" data-postall>Post all…</button></div>` +
      items.map((i) => `<div class="card clickable" data-open="${esc(i.id)}">
        <div class="top">${badges(i)}${who(i)}</div><div class="top">${loc(i)}</div>
        <div class="text short">${esc(i.title)}</div>
        <div class="draftline"><span class="col">Draft reply</span>${esc(S.drafts[i.id])}</div></div>`).join("");
  }

  function renderClaude(i) {
    if (!S.settings.ai) return `<div class="hint">Tip: turn on <b>Claude drafts</b> in Settings (⚙) and Claude will write this reply for you.</div>`;
    const busy = S.aiBusy.has(i.id);
    const meta = S.draftMeta[i.id] || {};
    const has = hasDraft(i.id) && meta.source === "ai";
    return `<div class="claude">
      <label class="sub" for="facts">Key facts for Claude (optional)</label>
      <input id="facts" data-id="${esc(i.id)}" value="${esc(S.facts[i.id] || "")}" placeholder="e.g. uploaded Q3 GL to Open Items Support yesterday">
      <div class="row-actions"><button class="primary" data-ai="${esc(i.id)}" ${busy ? "disabled" : ""}>${busy ? "✦ Claude is drafting…" : has ? "✦ Redraft with Claude" : "✦ Draft with Claude"}</button></div>
    </div>`;
  }

  function renderClaudeNotes(i) {
    const m = S.draftMeta[i.id] || {};
    if (m.source === "chrome" && hasDraft(i.id) && (m.reviewNotes || "").trim())
      return `<div class="claude-notes"><div class="cn-h" style="margin-top:0">Claude's notes for you</div><div style="white-space:pre-wrap">${esc(m.reviewNotes)}</div></div>`;
    if (m.source !== "ai" || !hasDraft(i.id)) return "";
    const conf = { high: ["b-posted", "High confidence"], medium: ["b-draft", "Check the details"], low: ["b-new", "Low confidence"] }[m.confidence] || ["b-fyi", ""];
    return `<div class="claude-notes"><span class="badge ${conf[0]}">${conf[1]}</span>
      ${(m.todo || []).length ? `<div class="cn-h">Before posting</div><ul>${m.todo.map((t) => `<li>${esc(t)}</li>`).join("")}</ul>` : ""}
      ${(m.questions || []).length ? `<div class="cn-h">To confirm</div><ul>${m.questions.map((t) => `<li>${esc(t)}</li>`).join("")}</ul>` : ""}
    </div>`;
  }

  function renderSuggestions(i) {
    const list = Suggest.rank(i, { limit: 3, excludeRef: refOf(i) });
    if (!list.length) return S.settings.ai ? "" : `<div class="sub" style="margin-bottom:8px">No similar past replies yet.</div>`;
    const inner = `${list.map((s, n) => `<div class="sugg">
        <div class="sugg-text">${esc(s.a)}</div>
        <div class="sugg-from"><span class="badge ${s.score >= Suggest.STRONG ? "b-posted" : "b-fyi"}">${s.score >= Suggest.STRONG ? "Close match" : "Partial match"}</span> Used for: “${esc(s.q.length > 110 ? s.q.slice(0, 110) + "…" : s.q)}” <span>· ${esc(s.src || "")}</span></div>
        <button class="link" data-use="${esc(i.id)}" data-n="${n}">Use this</button></div>`).join("")}`;
    return S.settings.ai
      ? `<details class="suggest"><summary class="suggest-head" style="cursor:pointer">Similar past replies (${list.length})</summary>${inner}</details>`
      : `<div class="suggest"><div class="suggest-head"><span>Suggested replies</span></div>${inner}</div>`;
  }

  function renderDetail(i) {
    if (!i) return "";
    const draft = S.drafts[i.id] || "";
    const meta = S.draftMeta[i.id] || {};
    const target = S.targets[i.id] || i.targets[0];
    const existing = target ? (S.current[i.sheet][i.key].cells[target] || "") : "";
    const others = i.cells.filter(([h]) => !["auditor", "client"].includes(OI.columnSide(h)));
    const log = S.posted[i.id] || [];
    let composer;
    if (!i.targets.length) {
      composer = `<div class="sub">This tab has no ${esc(CLI)} comment column, so replies can't be posted here. Reply in the sheet directly.</div>`;
    } else if (S.confirming === i.id) {
      const todo = (meta.todo || []).length ? `<p style="margin-top:6px"><b>Done these?</b></p><ul style="margin:0 0 8px;padding-left:18px">${meta.todo.map((t) => `<li>${esc(t)}</li>`).join("")}</ul>`
        : (meta.reviewNotes || "").trim() ? `<p style="margin-top:6px"><b>Claude's notes:</b></p><div style="white-space:pre-wrap;margin-bottom:8px">${esc(meta.reviewNotes)}</div>` : "";
      const placeholder = /\[[^\]]+\]/.test(draft) ? `<p style="color:var(--open)"><b>The reply still has a [placeholder] in it.</b></p>` : "";
      composer = `<div class="confirm"><p><b>Post this reply to ${esc(AUD)}'s file?</b><br>It will be added to <b>${esc(target)}</b> on ${esc(shortSheet(i.sheet))}, row ${i.row}. Everyone with access to the file will see it.</p>${todo}${placeholder}
        <div class="preview">${existing ? esc(existing) + "\n" : ""}<span class="add">${esc(OI.appendReply("", draft))}</span></div>
        <div class="row-actions"><button class="primary" data-confirm="${esc(i.id)}" ${S.busy ? "disabled" : ""}>${S.busy ? "Posting…" : "Yes, post it"}</button>
        <button data-cancel ${S.busy ? "disabled" : ""}>Cancel</button></div></div>`;
    } else {
      const note = meta.source === "ai" ? ""
        : meta.source === "library" ? "Copied from a past reply to a similar request. Edit it to fit this one before posting." : "";
      composer = `${renderClaude(i)}${renderSuggestions(i)}
        ${note ? `<div class="hint">${note}</div>` : ""}
        ${renderClaudeNotes(i)}
        <textarea id="draft" data-id="${esc(i.id)}" placeholder="Type your reply to ${esc(AUD)}…">${esc(draft)}</textarea>
        ${i.targets.length > 1 ? `<div class="field">Add to column <select id="target">${i.targets.map((t) => `<option ${t === target ? "selected" : ""}>${esc(t)}</option>`).join("")}</select></div>` : `<div class="field">Will be added to: <b style="color:var(--ink)">${esc(target)}</b></div>`}
        ${draft.trim() ? `<div class="preview">${existing ? esc(existing) + "\n" : ""}<span class="add">${esc(OI.appendReply("", draft))}</span></div>` : ""}
        <div class="row-actions"><button class="primary" data-post="${esc(i.id)}" ${draft.trim() ? "" : "disabled"}>Post reply…</button>
        ${draft.trim() ? `<button class="link" data-discard="${esc(i.id)}">Discard draft</button>` : ""}
        <span class="saved" id="saved">${draft.trim() ? "Draft saved" : ""}</span></div>`;
    }
    return `<div class="detail">
      <button class="link back" data-back>← Back</button>
      <div class="top" style="display:flex;gap:6px;flex-wrap:wrap;align-items:center">${badges(i)}<span class="badge s-${i.state}">${esc(i.status || STATE_LABEL[i.state])}</span></div>
      <h2>${esc(i.fund || "")}${i.topic ? " · " + esc(i.topic) : ""}</h2>
      <div style="margin-bottom:6px">${loc(i)}</div>
      <div class="sub" style="margin-bottom:2px">Your status (only on this computer; ${esc(AUD)}'s Status column isn't changed)</div>
      ${fcButtons(i)}
      ${i.change ? `<div class="section"><h3>What changed</h3>${diffBox(i) || `<div class="body">${CHANGE[i.change.type][0]}</div>`}
         <div class="row-actions"><button class="link" data-ack="${esc(i.id)}">Mark reviewed</button></div></div>` : ""}
      <div class="section"><h3>Request</h3><div class="body">${linkify(i.title)}</div></div>
      ${i.aud && i.aud !== i.title ? `<div class="section"><h3>${esc(AUD)} comments</h3><div class="body">${linkify(i.aud)}</div></div>` : ""}
      ${i.cli ? `<div class="section"><h3>${esc(CLI)} comments</h3><div class="body">${linkify(i.cli)}</div></div>` : ""}
      <div class="section"><h3>Reply to ${esc(AUD)}</h3>${composer}
        ${log.length ? `<div class="log">${log.map((l) => `<div>✓ Posted ${esc(fmtWhen(l.at))}: “${esc(l.text)}”</div>`).join("")}</div>` : ""}</div>
      ${others.length ? `<details class="section"><summary>All columns</summary><dl style="margin-top:8px">${others.map(([h, v]) => `<dt>${esc(h)}</dt><dd>${linkify(v)}</dd>`).join("")}</dl></details>` : ""}
    </div>`;
  }

  // ---------- Claude tab: a workspace laid out for Claude in Chrome ----------
  function deskItems() {
    const base = S.deskScope === "open"
      ? S.items.filter((i) => i.state !== "closed" && i.state !== "none")
      : S.firstRun ? OI.recent(S.items, RECENT_DAYS) : S.items.filter(isRequest);
    return base.filter((i) => i.targets.length && !(S.posted[i.id] && !i.change))
      .sort((a, b) => a.sheet.localeCompare(b.sheet) || a.row - b.row);
  }

  function chromePrompt(scheduled) {
    const url = /^https?:/i.test(Host.docKey()) ? Host.docKey() : "";
    const start = scheduled && url ? [
      `1. Open this workbook in Excel on the web: ${url}`,
      `2. On Excel's Home tab, click "Open Items". In the panel that opens, click the "Claude" tab, then "Open workspace window". Work in the "Claude workspace" window that opens.`,
    ] : [
      `1. Work in the "Claude workspace" window for the Open Items panel. If it isn't open: in the Excel tab, open the "Open Items" panel, click its "Claude" tab, then "Open workspace window".`,
      `2. In that window, start at the top.`,
    ];
    return [
      `Draft replies to ${AUD}'s open items for me.`,
      "",
      ...start,
      `3. Read the "Instructions for Claude" and "Team notes" and follow them. For each request listed, type a reply into its "Draft reply" box, and put anything I must do or confirm before posting into its "Notes for reviewer" box. Skip any request whose "Draft reply" box already has text.`,
      `4. For context you may click "Show the full list" in that window.`,
      `5. When you're done, give me a short morning update based on the "Today's update" section at the top of that window: what's new from ${AUD}, what changed, and which drafts you were unsure about.`,
      "",
      "Rules:",
      "- Never type into, edit, delete or format any cell of the spreadsheet itself.",
      `- Never click "Post", "Post all" or "Yes, post" anywhere. I review and post the replies myself.`,
      `- Don't use the panel's Settings, and don't change anything outside the panel's "Claude" tab.`,
      "",
      "When you're done, tell me how many drafts you wrote and which ones you were unsure about.",
    ].join("\n");
  }

  function deskCard(i, n, total) {
    const meta = S.draftMeta[i.id] || {};
    const label = `${n} of ${total}`;
    const others = i.cells.filter(([h]) => !["auditor", "client"].includes(OI.columnSide(h)) && h !== "Sl.No");
    return `<section class="card desk-item" aria-label="Request ${label}" data-desk="${esc(i.id)}">
      <div class="top"><b>Request ${label}</b>${badges(i)}</div>
      <div class="kv">Location: ${esc(i.sheet)}, row ${i.row}</div>
      ${i.fund ? `<div class="kv">Fund: ${esc(i.fund)}</div>` : ""}${i.topic ? `<div class="kv">Topic: ${esc(i.topic)}</div>` : ""}
      ${i.status ? `<div class="kv">Status: ${esc(i.status)}</div>` : ""}${i.date ? `<div class="kv">Date: ${esc(i.date)}</div>` : ""}
      <div class="kh">Request</div><div class="kb">${esc(i.title)}</div>
      ${i.aud && i.aud !== i.title ? `<div class="kh">${esc(AUD)} comments</div><div class="kb">${esc(i.aud)}</div>` : ""}
      ${i.cli ? `<div class="kh">Existing ${esc(CLI)} comments</div><div class="kb">${esc(i.cli)}</div>` : ""}
      ${i.change && i.change.details.length ? `<div class="kh">What just changed</div><div class="kb">${i.change.details.map((d) => `${esc(d.column)}: ${d.before ? `"${esc(d.before)}" → ` : ""}"${esc(d.after)}"`).join("<br>")}</div>` : ""}
      ${S.facts[i.id] ? `<div class="kh">Key facts from the team</div><div class="kb">${esc(S.facts[i.id])}</div>` : ""}
      <label class="kh" for="desk-draft-${n}">Draft reply for request ${label}</label>
      <textarea id="desk-draft-${n}" class="desk-draft" data-id="${esc(i.id)}" aria-label="Draft reply for request ${label}" placeholder="Reply to ${esc(AUD)}…">${esc(S.drafts[i.id] || "")}</textarea>
      <label class="kh" for="desk-notes-${n}">Notes for reviewer for request ${label} (to-dos and things to confirm)</label>
      <textarea id="desk-notes-${n}" class="desk-notes" data-id="${esc(i.id)}" aria-label="Notes for reviewer for request ${label}" placeholder="e.g. Upload the Q3 tie-out first. Confirm which fund folder.">${esc(meta.reviewNotes || "")}</textarea>
      <div class="sub desk-saved" data-saved="${esc(i.id)}">${hasDraft(i.id) ? "Draft saved" : ""}</div>
    </section>`;
  }

  // ---------- pop-out workspace window (readable by Claude in Chrome in Excel on the web) ----------
  function deskSet(id, field, value) {
    const m = S.draftMeta[id] || (S.draftMeta[id] = { source: "chrome", at: new Date().toISOString() });
    if (field === "draft") {
      S.drafts[id] = value;
      if (!m.source || m.source === "library") m.source = "chrome";
      else if (m.source !== "chrome") m.edited = true;
    } else m.reviewNotes = value;
    saveDrafts();
  }

  function deskPayload() {
    const items = deskItems();
    const changes = S.items.filter((i) => i.change);
    const line = (i) => `${CHANGE[i.change.type][0]} · ${i.fund || ""}${i.topic ? " · " + i.topic : ""} · ${shortSheet(i.sheet)}, row ${i.row}: ${(i.change.type === "auditor" && i.aud ? i.aud : i.title || "").slice(0, 160)}`;
    const summary = S.firstRun ? { first: true, since: "", lines: OI.recent(S.items, RECENT_DAYS).map((i) => `${i.fund || ""}${i.topic ? " · " + i.topic : ""} · ${shortSheet(i.sheet)}, row ${i.row}: ${(i.title || "").slice(0, 160)}`) }
      : { first: false, since: fmtWhen(S.reviewedAt), requests: changes.filter(isRequest).map(line), other: changes.filter((i) => !isRequest(i)).map(line), removed: S.removed,
          open: S.items.filter((i) => i.state !== "closed" && i.state !== "none").length,
          mine: Object.fromEntries(Object.keys(FC_STATUS).map((k) => [FC_STATUS[k], S.items.filter((i) => S.fc[i.id] === k).length])) };
    return {
      summary, title: Host.docName(), auditor: AUD, client: CLI, prompt: chromePrompt(),
      rules: Suggest.rules({ auditor: AUD, client: CLI }), notes: S.settings.notes || "",
      context: Suggest.workbookContext(S.items, { auditor: AUD, client: CLI }),
      items: items.map((i) => ({
        id: i.id, sheet: i.sheet, row: i.row, fund: i.fund, topic: i.topic, status: i.status, date: i.date,
        badge: i.change ? CHANGE[i.change.type][0] : "", request: i.title, aud: i.aud && i.aud !== i.title ? i.aud : "", cli: i.cli || "",
        changed: i.change && i.change.details.length ? i.change.details.map((d) => `${d.column}: ${d.before ? `"${d.before}" → ` : ""}"${d.after}"`).join("\n") : "",
        facts: S.facts[i.id] || "", draft: S.drafts[i.id] || "", notes: (S.draftMeta[i.id] || {}).reviewNotes || "",
      })),
    };
  }

  function sendPayload() {
    if (!S.popout) return;
    const text = JSON.stringify(deskPayload());
    const size = 20000, n = Math.ceil(text.length / size);
    for (let k = 0; k < n; k++) S.popout.send({ t: "chunk", k, n, s: text.slice(k * size, (k + 1) * size) });
  }

  async function openPopout() {
    if (S.popout) { sendPayload(); return banner("The workspace window is already open. Look for it behind Excel.", "info"); }
    try {
      S.popout = await Host.openWindow("desk.html" + location.search, (msg) => {
        if (msg.t === "ready") sendPayload();
        if (msg.t === "draft" || msg.t === "notes") {
          deskSet(msg.id, msg.t, msg.text);
          $("n-drafts").textContent = draftIds().length || "";
          if (S.view === "claude" && !S.detail && document.activeElement.tagName !== "TEXTAREA") render();
        }
      }, () => { S.popout = null; render(); });
      banner("Workspace window opened. In that window, open Claude and paste the prompt. Drafts appear here as Claude types.", "info");
      render();
    } catch (e) { banner(esc(e.message), "warn"); }
  }

  function renderDesk() {
    const items = deskItems();
    const notes = (S.settings.notes || "").trim();
    const opt = (v, l) => `<option value="${v}" ${S.deskScope === v ? "selected" : ""}>${l}</option>`;
    const todo = items.filter((i) => !hasDraft(i.id)).length;
    return `<div class="section desk-intro">
        <h3>Draft with Claude in Chrome</h3>
        <div class="body">Use your Claude subscription, at no extra cost: copy the prompt, open the Claude side panel in Chrome, paste it and press Enter. Claude fills in the boxes below; nothing is posted. Then review and post from <b>Drafts</b>.</div>
        <div class="row-actions"><button class="primary" data-popout>${S.popout ? "Workspace window is open" : "Open workspace window"}</button><button data-copy-prompt>Copy prompt</button><span class="sub" id="copied"></span></div>
        <div class="sub" style="margin-top:6px">In Excel on the web, use the workspace window: Claude in Chrome can read it there. In the desktop app, Claude can work right here in this tab.</div>
        <details><summary class="sub" style="cursor:pointer">Show the prompt</summary><pre class="prompt">${esc(chromePrompt())}</pre></details>
        <details style="margin-top:6px"><summary class="sub" style="cursor:pointer"><b>Skip the copy-paste:</b> save it as a Claude shortcut or schedule</summary>
          <ol class="sub" style="padding-left:18px;margin:6px 0">
            <li>Copy the prompt below and paste it into Claude in Chrome once.</li>
            <li>Save it as a shortcut: hover over your message and click the save icon. Next time, type <b>/</b> and pick it.</li>
            <li>To run it automatically, click the clock icon at the top of Claude's side panel and pick the shortcut and a time (for example weekdays at 8am). Excel must be signed in on this computer and Chrome open.</li>
          </ol>
          ${/^https?:/i.test(Host.docKey()) ? "" : `<div class="hint">This workbook isn't stored online, so the shortcut can't open it by itself. Open it in Excel on the web first.</div>`}
          <div class="row-actions"><button data-copy-sched>Copy shortcut prompt</button><span class="sub" id="copied2"></span></div>
          <pre class="prompt">${esc(chromePrompt(true))}</pre></details>
      </div>
      <section class="section" aria-label="Instructions for Claude"><h3>Instructions for Claude</h3><pre class="prompt">${esc(Suggest.rules({ auditor: AUD, client: CLI }))}
- Write the reply in the "Draft reply" box, and the to-dos, things to confirm and your confidence (high / medium / low) in the "Notes for reviewer" box.
- Never edit the spreadsheet and never click Post. The team posts the replies.</pre></section>
      <section class="section" aria-label="Team notes"><h3>Team notes</h3><div class="body" style="white-space:pre-wrap">${notes ? esc(notes) : `<span class="sub">None yet. Add standing facts in Settings (⚙).</span>`}</div></section>
      <div class="toolbar"><select id="desk-scope">${opt("new", S.firstRun ? `Requests from the last ${RECENT_DAYS} days` : "New requests and follow-ups")}${opt("open", "All requests that aren't closed")}</select>
        <span class="sub grow" style="text-align:right">${items.length} request${items.length === 1 ? "" : "s"}${items.length ? `, ${todo} without a draft` : ""}</span></div>
      ${items.length ? items.map((i, n) => deskCard(i, n + 1, items.length)).join("") : `<div class="empty">No requests to draft. Pick “All requests that aren't closed” above to draft others.</div>`}
      ${items.length ? `<div class="sub" style="margin:10px 0">End of the list. Review and post the drafts from the <button class="link" data-view="drafts">Drafts</button> tab.</div>` : ""}
      <section class="section" aria-label="Full list for context">
        <div class="row-actions" style="margin-top:0"><button data-desk-context>${S.deskContext ? "Hide the full list" : "Show the full list"}</button><span class="sub">Every row on every tab, as text, for context.</span></div>
        ${S.deskContext ? `<pre class="prompt">${esc(Suggest.workbookContext(S.items, { auditor: AUD, client: CLI }))}</pre>` : ""}
      </section>`;
  }

  function renderSettings() {
    const st = S.settings;
    return `<div class="section"><h3>Claude drafts</h3>
        <label class="check"><input type="checkbox" id="set-ai" ${st.ai ? "checked" : ""}> Let Claude (Anthropic) write reply drafts</label>
        <div class="hint" style="margin-top:8px">Claude reads the whole open items list (every tab) plus the notes below to write each draft, so that text is sent to Anthropic's API. Check that your firm is OK with that before turning it on. Nothing is ever posted without your confirmation.</div>
        <div class="field" style="display:block;margin-top:8px">Anthropic API key<br>
          <input type="password" id="set-key" value="${esc(st.apiKey)}" placeholder="sk-ant-…" autocomplete="off" class="wide"></div>
        <div class="sub" style="margin-top:4px">Create one at console.anthropic.com and set a monthly spend limit there. Saved on this computer only. A draft typically costs a few cents.</div>
        <div class="field" style="display:block;margin-top:10px">Team notes for Claude (standing facts it can rely on)<br>
          <textarea id="set-notes" class="wide" style="min-height:110px" placeholder="e.g.&#10;Support goes in the Open Items Supports folder on ${esc(AUD)}'s SharePoint, one subfolder per fund.&#10;SALY = same as last year; refer ${esc(AUD)} to prior-year documents.&#10;Bank and brokerage statements are usually available by the 10th of the next month.">${esc(st.notes || "")}</textarea></div></div>
      <div class="section"><h3>Automatic drafts</h3>
        <label class="check"><input type="checkbox" id="set-auto" ${st.autoSuggest ? "checked" : ""}> Draft replies automatically when new requests arrive</label>
        <div class="sub" style="margin-top:6px">${st.ai ? "Claude drafts each new request." : "Without Claude, only requests that closely match a past reply get a draft."} Drafts wait in <b>Drafts</b> until you post them.</div></div>
      <div class="section"><h3>Past replies</h3>
        <div class="body"><b>${Suggest.count()}</b> past replies learned${st.ai ? " (Claude uses them as examples of your tone)" : ""}.</div>
        <div class="sub" style="margin:6px 0">Learned automatically from the ${esc(CLI)} comments in workbooks you open with this panel and from replies you post. To add an older list, open it, open this panel and click:</div>
        <div class="row-actions"><button data-learn>Learn from this workbook</button><button class="link" data-forget>Clear</button></div></div>`;
  }

  // ---------- events ----------
  document.addEventListener("click", async (e) => {
    const t = e.target.closest("button, .card.clickable");
    if (!t || t.disabled) return;
    const d = t.dataset;
    if (d.goto) { e.stopPropagation(); const i = S.items.find((x) => x.id === d.goto); return Host.goTo(i.sheet, i.row).catch((er) => banner(esc(er.message), "err")); }
    if (d.view) { S.view = d.view; S.detail = null; S.confirming = null; S.batchConfirm = false; render(); return window.scrollTo(0, 0); }
    if (t.id === "settings") { S.view = "settings"; S.detail = null; render(); return window.scrollTo(0, 0); }
    if (d.open) { S.detail = d.open; S.confirming = null; render(); return window.scrollTo(0, 0); }
    if (d.back !== undefined) { S.detail = null; S.confirming = null; return render(); }
    if (d.fc) {
      if (S.fc[d.fc] === d.v) delete S.fc[d.fc]; else S.fc[d.fc] = d.v;
      if (S.fc[d.fc] && d.v !== "todo") markReviewedQuiet(d.fc);
      store.set("fcStatus", S.fc);
      return render();
    }
    if (d.ack) return markReviewed([d.ack]);
    if (d.ackall !== undefined) return markReviewed(null);
    if (d.post) { S.confirming = d.post; return render(); }
    if (d.cancel !== undefined) { S.confirming = null; return render(); }
    if (d.confirm) return post(d.confirm);
    if (d.postall !== undefined) { S.batchConfirm = true; render(); return window.scrollTo(0, 0); }
    if (d.postallCancel !== undefined) { S.batchConfirm = false; return render(); }
    if (d.postallConfirm !== undefined) return postAll(draftIds());
    if (d.use) {
      const i = S.items.find((x) => x.id === d.use);
      const s = Suggest.rank(i, { limit: 3, excludeRef: refOf(i) })[Number(d.n)];
      if (s) { setDraft(i.id, s.a, "library"); render(); const ta = $("draft"); if (ta) ta.focus(); }
      return;
    }
    if (d.ai) { const i = S.items.find((x) => x.id === d.ai); return aiFill(i); }
    if (d.copyPrompt !== undefined || d.copySched !== undefined) {
      const sched = d.copySched !== undefined;
      const text = chromePrompt(sched);
      const done = () => { const c = $(sched ? "copied2" : "copied"); if (c) c.textContent = "Copied. Paste it into Claude in Chrome."; };
      (navigator.clipboard && navigator.clipboard.writeText ? navigator.clipboard.writeText(text) : Promise.reject())
        .then(done, () => {
          const ta = document.createElement("textarea"); ta.value = text; document.body.appendChild(ta); ta.select();
          try { document.execCommand("copy"); done(); } catch (er) { banner("Couldn't copy. Open “Show the prompt” and copy it by hand.", "warn"); }
          ta.remove();
        });
      return;
    }
    if (d.popout !== undefined) return openPopout();
    if (d.deskContext !== undefined) { S.deskContext = !S.deskContext; return render(); }
    if (d.discard) { delete S.drafts[d.discard]; delete S.draftMeta[d.discard]; saveDrafts(); return render(); }
    if (d.suggestNew !== undefined) return suggestFor(S.items.filter(isRequest));
    if (d.suggestRecent !== undefined) return suggestFor(OI.recent(S.items, RECENT_DAYS));
    if (d.learn !== undefined) {
      const n = Suggest.harvest(S.items, Host.docName(), Host.docKey(), CLI);
      banner(n ? `Learned ${n} new past repl${n === 1 ? "y" : "ies"} from this workbook.` : "Nothing new to learn here; this workbook's replies are already in the library.", "info");
      return render();
    }
    if (d.forget !== undefined) { Suggest.forget(); banner("Library cleared. It will re-learn from the workbooks you open.", "info"); return render(); }
    if (t.id === "refresh") { S.confirming = null; return load(); }
    if (d.reload !== undefined) return load();
  });

  let saveTimer;
  document.addEventListener("input", (e) => {
    if (e.target.id === "draft") {
      const id = e.target.dataset.id;
      S.drafts[id] = e.target.value;
      if (S.draftMeta[id]) S.draftMeta[id].edited = true;
      clearTimeout(saveTimer);
      saveTimer = setTimeout(() => {
        saveDrafts();
        // refresh preview + button without losing the cursor
        const pos = e.target.selectionStart;
        render();
        const ta = $("draft"); if (ta) { ta.focus(); ta.setSelectionRange(pos, pos); }
      }, 450);
    }
    if (e.target.classList && (e.target.classList.contains("desk-draft") || e.target.classList.contains("desk-notes"))) {
      const id = e.target.dataset.id;
      deskSet(id, e.target.classList.contains("desk-draft") ? "draft" : "notes", e.target.value);
      const sv = document.querySelector(`[data-saved="${CSS.escape(id)}"]`); if (sv) sv.textContent = hasDraft(id) ? "Draft saved" : "";
      $("n-drafts").textContent = draftIds().length || "";
    }
    if (e.target.id === "q") {
      S.q = e.target.value;
      $("list").innerHTML = listHtml(filteredAll());
    }
    if (e.target.id === "set-key") { S.settings.apiKey = e.target.value.trim(); saveSettings(); }
    if (e.target.id === "set-notes") { S.settings.notes = e.target.value; saveSettings(); }
    if (e.target.id === "facts") { S.facts[e.target.dataset.id] = e.target.value; store.set("facts", S.facts); }
  });

  document.addEventListener("change", (e) => {
    if (e.target.id === "sf") { S.stateFilter = e.target.value; render(); }
    if (e.target.id === "desk-scope") { S.deskScope = e.target.value; render(); }
    if (e.target.id === "target") { S.targets[S.detail] = e.target.value; store.set("targets", S.targets); render(); }
    if (e.target.id === "set-auto") { S.settings.autoSuggest = e.target.checked; saveSettings(); }
    if (e.target.id === "set-ai") { S.settings.ai = e.target.checked; saveSettings(); render(); }
  });

  // Live updates: re-read when the workbook changes (debounced). Don't interrupt typing.
  let changeTimer;
  function onWorkbookChange() {
    clearTimeout(changeTimer);
    changeTimer = setTimeout(() => {
      const typing = document.activeElement && ["TEXTAREA", "INPUT"].includes(document.activeElement.tagName);
      if (typing || S.busy || S.confirming || S.batchConfirm) {
        S.dirty = true;
        banner("The workbook has changed.", "warn", `<button data-reload>Refresh</button>`);
      } else load({ quiet: true });
    }, 2000);
  }

  // ---------- start ----------
  Host.ready().then((ok) => {
    if (!ok) { banner("Open this panel from Excel (Home tab → Open Items).", "warn"); setMeta(""); return; }
    storeKey = "oi.v1." + hashKey(Host.docKey());
    loadSettings();
    S.drafts = store.get("drafts", {});
    S.draftMeta = store.get("draftMeta", {});
    S.targets = store.get("targets", {});
    S.posted = store.get("posted", {});
    S.fc = store.get("fcStatus", {});
    S.facts = store.get("facts", {});
    Host.onChange(onWorkbookChange);
    load();
  });

  function hashKey(s) {
    let h = 0;
    for (let i = 0; i < s.length; i++) h = (Math.imul(31, h) + s.charCodeAt(i)) | 0;
    return (h >>> 0).toString(36);
  }
})();
