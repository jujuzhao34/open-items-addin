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
    settings: { autoSuggest: true, ai: false, apiKey: "" },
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
      const text = await Suggest.aiDraft({ ...i, ref: refOf(i) }, { apiKey: S.settings.apiKey, auditor: AUD, client: CLI });
      if (text) setDraft(i.id, text, "ai");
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
    let local = 0, ai = 0, failed = null;
    for (const i of todo) {
      if (S.settings.ai && S.settings.apiKey) {
        const r = await aiFill(i, { quiet: true });
        if (r === true) { ai++; continue; }
        failed = failed || r;
      }
      const t = bestLocal(i);
      if (t) { setDraft(i.id, t, "library"); local++; }
    }
    render();
    if (!quiet || ai || local) {
      const n = ai + local;
      const msg = n ? `Suggested ${n} draft${n === 1 ? "" : "s"}${ai && local ? ` (${ai} by AI, ${local} from past replies)` : ai ? " with AI" : " from past replies"}. Review them in <b>Drafts</b> before posting.`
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
      b += src === "ai" ? `<span class="badge b-draft">AI draft</span>` : src === "library" ? `<span class="badge b-draft">Suggested</span>` : `<span class="badge b-draft">Draft</span>`;
    }
    if (S.aiBusy.has(i.id)) b += `<span class="badge b-fyi">Drafting…</span>`;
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
        ${rec.some((i) => i.targets.length && !hasDraft(i.id)) ? `<button data-suggest-recent>✦ Suggest replies</button>` : ""}</div>`;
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
    if (canSuggest) html += `<div class="toolbar"><button data-suggest-new>✦ Suggest replies for new requests</button></div>`;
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

  function renderSuggestions(i) {
    const list = Suggest.rank(i, { limit: 3, excludeRef: refOf(i) });
    const ai = S.settings.ai;
    const aiBtn = ai ? `<button data-ai="${esc(i.id)}" ${S.aiBusy.has(i.id) ? "disabled" : ""}>${S.aiBusy.has(i.id) ? "✦ Drafting…" : "✦ Draft with AI"}</button>` : "";
    if (!list.length && !ai) return `<div class="sub" style="margin-bottom:8px">No similar past replies yet. They're learned from the ${esc(CLI)} comments in this and other workbooks you open, and from replies you post.</div>`;
    return `<div class="suggest"><div class="suggest-head"><span>Suggested replies</span>${aiBtn}</div>
      ${list.map((s, n) => `<div class="sugg">
        <div class="sugg-text">${esc(s.a)}</div>
        <div class="sugg-from"><span class="badge ${s.score >= Suggest.STRONG ? "b-posted" : "b-fyi"}">${s.score >= Suggest.STRONG ? "Close match" : "Partial match"}</span> Used for: “${esc(s.q.length > 110 ? s.q.slice(0, 110) + "…" : s.q)}” <span>· ${esc(s.src || "")}</span></div>
        <button class="link" data-use="${esc(i.id)}" data-n="${n}">Use this</button></div>`).join("") || `<div class="sub">No similar past replies found.</div>`}
      </div>`;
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
      composer = `<div class="confirm"><p><b>Post this reply to ${esc(AUD)}'s file?</b><br>It will be added to <b>${esc(target)}</b> on ${esc(shortSheet(i.sheet))}, row ${i.row}. Everyone with access to the file will see it.</p>
        <div class="preview">${existing ? esc(existing) + "\n" : ""}<span class="add">${esc(OI.appendReply("", draft))}</span></div>
        <div class="row-actions"><button class="primary" data-confirm="${esc(i.id)}" ${S.busy ? "disabled" : ""}>${S.busy ? "Posting…" : "Yes, post it"}</button>
        <button data-cancel ${S.busy ? "disabled" : ""}>Cancel</button></div></div>`;
    } else {
      const note = meta.source === "ai" ? "Drafted by AI from similar past replies. Check names, dates and folders before posting."
        : meta.source === "library" ? "Copied from a past reply to a similar request. Edit it to fit this one before posting." : "";
      composer = `${renderSuggestions(i)}
        ${note ? `<div class="hint">${note}</div>` : ""}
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
    return `<div class="section"><h3>Suggested replies</h3>
        <label class="check"><input type="checkbox" id="set-auto" ${st.autoSuggest ? "checked" : ""}> Automatically draft replies for new requests</label>
        <div class="sub" style="margin-top:6px">Drafts are never posted on their own. They wait in <b>Drafts</b> until you post them.</div></div>
      <div class="section"><h3>Past replies library</h3>
        <div class="body"><b>${Suggest.count()}</b> past replies learned.</div>
        <div class="sub" style="margin:6px 0">They're picked up automatically from the ${esc(CLI)} comments in every workbook you open with this panel, plus every reply you post. To teach it more, open an older list (for example last year's PBC list), open this panel there, and click:</div>
        <div class="row-actions"><button data-learn>Learn from this workbook</button><button class="link" data-forget>Clear library</button></div>
        <div class="sub" style="margin-top:6px">Stored on this computer only.</div></div>
      <div class="section"><h3>AI drafts (optional)</h3>
        <label class="check"><input type="checkbox" id="set-ai" ${st.ai ? "checked" : ""}> Use Claude (Anthropic) to write drafts</label>
        <div class="hint" style="margin-top:8px">When this is on, the request text, ${esc(AUD)}'s comments and similar past replies are sent to Anthropic's API to write each draft. Check that your firm is OK with that before turning it on.</div>
        <div class="field" style="display:block;margin-top:8px">Anthropic API key<br>
          <input type="password" id="set-key" value="${esc(st.apiKey)}" placeholder="sk-ant-…" autocomplete="off" style="width:100%;margin-top:4px;border:1px solid var(--line);border-radius:6px;padding:5px 8px"></div>
        <div class="sub" style="margin-top:6px">Get a key at console.anthropic.com (set a monthly spend limit there). It's saved on this computer only.</div></div>`;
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
  });

  document.addEventListener("change", (e) => {
    if (e.target.id === "sf") { S.stateFilter = e.target.value; render(); }
    if (e.target.id === "target") { S.targets[S.detail] = e.target.value; store.set("targets", S.targets); render(); }
    if (e.target.id === "set-auto") { S.settings.autoSuggest = e.target.checked; saveSettings(); }
    if (e.target.id === "set-ai") { S.settings.ai = e.target.checked; saveSettings(); }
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
    Host.onChange(onWorkbookChange);
    load();
  });

  function hashKey(s) {
    let h = 0;
    for (let i = 0; i < s.length; i++) h = (Math.imul(31, h) + s.charCodeAt(i)) | 0;
    return (h >>> 0).toString(36);
  }
})();
