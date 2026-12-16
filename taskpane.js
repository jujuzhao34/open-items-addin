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
  };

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
    else main.innerHTML = renderDrafts(dIds);
    window.scrollTo(0, scroll);
  }

  function badges(i) {
    let b = "";
    if (i.change) b += `<span class="badge ${CHANGE[i.change.type][1]}">${CHANGE[i.change.type][0]}</span>`;
    if (hasDraft(i.id)) {
      const src = (S.draftMeta[i.id] || {}).source;
      b += src === "ai" ? `<span class="badge b-draft">Claude draft</span>` : src === "library" ? `<span class="badge b-draft">Suggested</span>` : `<span class="badge b-draft">Draft</span>`;
    }
    if (S.aiBusy.has(i.id)) b += `<span class="badge b-fyi">Claude is drafting…</span>`;
    if (S.posted[i.id]) b += `<span class="badge b-posted">Replied</span>`;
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
    let html = "";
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

  function card(i, { review }) {
    const showText = !(i.change && i.change.details.length && i.change.type !== "auditor");
    return `<div class="card">
      <div class="top">${badges(i)}${who(i)}</div>
      <div class="top">${loc(i)}</div>
      ${showText ? `<div class="text">${esc(i.title)}</div>` : ""}
      ${diffBox(i)}
      ${hasDraft(i.id) ? `<div class="draftline"><span class="col">Draft reply</span>${esc(S.drafts[i.id])}</div>` : ""}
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
        <select id="sf">${opt("active", "Not closed")}${opt("recent", `Last ${RECENT_DAYS} days`)}${opt("open", "Open")}${opt("review", "Under review")}${opt("closed", "Closed")}${opt("all", "Everything")}</select>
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
        ${items.map((i) => `<div class="preview" style="margin-top:6px"><div class="loc">${esc(i.fund || "")}${i.topic ? " · " + esc(i.topic) : ""} · ${esc(shortSheet(i.sheet))}, row ${i.row}</div><span class="add">${esc(OI.appendReply("", S.drafts[i.id]))}</span></div>`).join("")}
        <div class="row-actions"><button class="primary" data-postall-confirm ${S.busy ? "disabled" : ""}>${S.busy ? "Posting…" : `Yes, post all ${items.length}`}</button>
        <button data-postall-cancel ${S.busy ? "disabled" : ""}>Cancel</button></div></div>`;
    }
    const suggested = items.filter((i) => ["ai", "library"].includes((S.draftMeta[i.id] || {}).source)).length;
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
      const todo = (meta.todo || []).length ? `<p style="margin-top:6px"><b>Done these?</b></p><ul style="margin:0 0 8px;padding-left:18px">${meta.todo.map((t) => `<li>${esc(t)}</li>`).join("")}</ul>` : "";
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
      <div style="margin-bottom:10px">${loc(i)}</div>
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
