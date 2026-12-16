/* Open Items task pane UI. Uses window.Host (Excel or a test mock) and OI (engine.js). */
(() => {
  const STATE_LABEL = { open: "Open", review: "Under review", closed: "Closed", none: "No status" };
  // Auditor / client names come from the manifest's URL settings.
  const PARAMS = new URLSearchParams(location.search);
  OI.configure({ auditor: PARAMS.get("auditor"), client: PARAMS.get("client"), clientAlt: PARAMS.get("clientAlt") });
  const AUD = OI.cfg.auditor, CLI = OI.cfg.client;
  const CHANGE = {
    new_tab: ["New tab", "b-new"], new_row: ["New request", "b-new"], auditor: [`${AUD} follow-up`, "b-new"],
    status: ["Status change", "b-fyi"], client: [`${CLI} comment changed`, "b-fyi"], edit: ["Edited", "b-fyi"],
  };
  // The team's own status per request. Kept on this computer; the auditor's Status column is never changed.
  const FC_STATUS = { todo: "To do", progress: "In progress", waiting: `Waiting on ${AUD}`, done: "Done" };

  const S = {
    view: "new", detail: null, q: "", stateFilter: "active", sort: "newest",
    current: null, items: [], snap: null, reviewedAt: null, firstRun: false, removed: 0,
    drafts: {}, targets: {}, posted: {}, fc: {}, confirming: null, batchConfirm: false,
    busy: false, dirty: false, loadedAt: null,
  };

  const $ = (id) => document.getElementById(id);
  const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const linkify = (s) => esc(s).replace(/(https?:\/\/[^\s<]+)/g, '<a href="$1" target="_blank" rel="noopener">open link ↗</a>');
  const shortSheet = (s) => s.replace(/^(\d+)\.\s*/, "Tab $1 · ");
  const isRequest = (i) => i.change && ["new_tab", "new_row", "auditor"].includes(i.change.type);
  const fmtWhen = (iso) => iso ? new Date(iso).toLocaleString(undefined, { month: "short", day: "numeric", hour: "numeric", minute: "2-digit" }) : "";
  const hasDraft = (id) => !!(S.drafts[id] && S.drafts[id].trim());

  // ---------- storage (kept on this computer, never in the workbook) ----------
  let storeKey = "oi.v1.default";
  const store = {
    get(name, dflt) { try { return JSON.parse(localStorage.getItem(`${storeKey}.${name}`)) ?? dflt; } catch (e) { return dflt; } },
    set(name, v) { localStorage.setItem(`${storeKey}.${name}`, JSON.stringify(v)); },
  };
  const saveDrafts = () => store.set("drafts", S.drafts);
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
      banner("");
      render();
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
    log.push({ at: new Date().toISOString(), text, column: target, row: rec.row });
    S.posted[id] = log; store.set("posted", S.posted);
    delete S.drafts[id]; saveDrafts();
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
    const notClosed = S.items.filter((i) => i.state !== "closed" && i.state !== "none").length;
    setMeta(`${Host.docName()} · reviewed ${fmtWhen(S.reviewedAt)} · ${notClosed} not closed`);

    const main = $("main");
    const scroll = window.scrollY;
    if (S.detail) main.innerHTML = renderDetail(S.items.find((i) => i.id === S.detail));
    else if (S.view === "new") main.innerHTML = renderNew(newItems);
    else if (S.view === "all") main.innerHTML = renderAll();
    else main.innerHTML = renderDrafts(dIds);
    window.scrollTo(0, scroll);
  }

  function badges(i) {
    let b = "";
    if (i.change) b += `<span class="badge ${CHANGE[i.change.type][1]}">${CHANGE[i.change.type][0]}</span>`;
    if (hasDraft(i.id)) b += `<span class="badge b-draft">Draft</span>`;
    if (S.posted[i.id]) b += `<span class="badge b-posted">Replied</span>`;
    if (S.fc[i.id]) b += `<span class="badge fc-${S.fc[i.id]}">${esc(FC_STATUS[S.fc[i.id]])}</span>`;
    return b;
  }

  function who(i) {
    return `<span class="who">${esc(i.fund || "")}</span>${i.topic ? `<span>· ${esc(i.topic)}</span>` : ""}`;
  }

  function loc(i) {
    return `<button class="link loc" data-goto="${esc(i.id)}" title="Show this row in Excel">${esc(shortSheet(i.sheet))}, row ${i.row}</button>${i.date ? `<span class="loc">· ${esc(i.date)}</span>` : ""}${latestNote(i)}`;
  }

  // When the auditor followed up after the request date, show that date: it's what "Most recent" sorts by.
  function latestNote(i) {
    const d = OI.latestDate(i);
    return d && d !== i.date ? `<span class="loc">· ${esc(AUD)} follow-up ${esc(d)}</span>` : "";
  }

  function diffBox(i) {
    if (!i.change || !i.change.details.length) return "";
    return `<div class="diff">${i.change.details.map((d) => {
      const short = (d.before + d.after).length < 60 && !/\n/.test(d.before + d.after);
      const before = d.before ? `<del>${esc(d.before)}</del>${short ? " → " : "\n"}` : "";
      return `<div><div class="col">${esc(d.column)}</div>${before}${linkify(d.after || "(cleared)")}</div>`;
    }).join("")}</div>`;
  }

  function fcButtons(i) {
    return `<div class="fcrow" role="group" aria-label="${esc(CLI)} status">${Object.entries(FC_STATUS).map(([k, l]) =>
      `<button class="fcb ${S.fc[i.id] === k ? "on fc-" + k : ""}" data-fc="${esc(i.id)}" data-v="${k}">${esc(l)}</button>`).join("")}</div>`;
  }

  function renderNew(newItems) {
    let html = "";
    if (S.firstRun) {
      return `<div class="banner info" style="margin:0 0 10px">First time on this workbook, so the current state is saved as the starting point. From now on, anything ${esc(AUD)} adds will show up here.</div>
        <div class="empty">To see every request, newest first, open <button class="link" data-view="all">All</button>.</div>`;
    }
    if (!newItems.length) {
      return `<div class="empty"><div class="big">✓</div>Nothing new since you last reviewed.<div class="sub">${esc(fmtWhen(S.reviewedAt))}</div></div>` +
        (S.removed ? `<div class="sub" style="text-align:center">${S.removed} row(s) were removed from the sheet. <button class="link" data-ackall>Dismiss</button></div>` : "");
    }
    const reqs = newItems.filter(isRequest), fyi = newItems.filter((i) => !isRequest(i));
    html += `<div class="toolbar"><span class="sub grow">${reqs.length} new request${reqs.length === 1 ? "" : "s"} or follow-up${reqs.length === 1 ? "" : "s"}${fyi.length ? `, ${fyi.length} other update${fyi.length === 1 ? "" : "s"}` : ""}</span>
      <button class="primary" data-ackall>Mark all reviewed</button></div>`;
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
      ${fcButtons(i)}
      <div class="foot">
        <button data-open="${esc(i.id)}">${hasDraft(i.id) ? "Review reply" : "Reply"}</button>
        <span class="grow"></span>
        ${review ? `<button class="link" data-ack="${esc(i.id)}">Mark reviewed</button>` : ""}
      </div></div>`;
  }

  /** Newest / oldest by the item's latest date (undated items last), or the sheet's own order. */
  function sorted(items) {
    if (S.sort === "sheet") return items;
    const dir = S.sort === "oldest" ? 1 : -1;
    return items.map((i, n) => ({ i, n, d: OI.latestDate(i) }))
      .sort((a, b) => (!a.d - !b.d) || (a.d && b.d && a.d !== b.d ? dir * a.d.localeCompare(b.d) : a.n - b.n))
      .map((x) => x.i);
  }

  function filteredAll() {
    const q = S.q.trim().toLowerCase();
    return sorted(S.items.filter((i) => {
      const f = S.stateFilter;
      if (f === "active" && (i.state === "closed" || i.state === "none")) return false;
      if (["open", "review", "closed"].includes(f) && i.state !== f) return false;
      if (f.startsWith("fc:") && (f === "fc:none" ? !!S.fc[i.id] : S.fc[i.id] !== f.slice(3))) return false;
      if (q) {
        const hay = [i.fund, i.topic, i.title, i.status, i.sheet, S.drafts[i.id], ...i.cells.map((c) => c[1])].join(" ").toLowerCase();
        if (!q.split(/\s+/).every((w) => hay.includes(w))) return false;
      }
      return true;
    }));
  }

  function renderAll() {
    const rows = filteredAll();
    const opt = (v, l) => `<option value="${v}" ${S.stateFilter === v ? "selected" : ""}>${l}</option>`;
    return `<div class="toolbar">
        <input type="search" id="q" placeholder="Search…" value="${esc(S.q)}">
        <select id="sf">${opt("active", "Not closed")}${opt("open", "Open")}${opt("review", "Under review")}${opt("closed", "Closed")}${opt("all", "Everything")}<option disabled>── Your status ──</option>${opt("fc:none", "No status yet")}${Object.entries(FC_STATUS).map(([k, l]) => opt("fc:" + k, l)).join("")}</select>
      </div>
      <div class="toolbar"><span class="sub grow">${rows.length} item${rows.length === 1 ? "" : "s"}</span>
        <label class="sub" for="sort">Sort</label><select id="sort">${[["newest", "Most recent first"], ["oldest", "Least recent first"], ["sheet", "Sheet order"]].map(([v, l]) => `<option value="${v}" ${S.sort === v ? "selected" : ""}>${l}</option>`).join("")}</select></div>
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
    if (!ids.length) return `<div class="empty"><div class="big">✎</div>No drafts. Open any request and start typing a reply. Drafts are saved automatically until you post them.</div>`;
    const items = ids.map((id) => S.items.find((i) => i.id === id));
    if (S.batchConfirm) {
      return `<div class="confirm"><p><b>Post all ${items.length} replies to ${esc(AUD)}'s file?</b><br>Each one is added below the existing text in the ${esc(CLI)} column. Everyone with access to the file will see them.</p>
        ${items.map((i) => `<div class="preview" style="margin-top:6px"><div class="loc">${esc(i.fund || "")}${i.topic ? " · " + esc(i.topic) : ""} · ${esc(shortSheet(i.sheet))}, row ${i.row}</div><span class="add">${esc(OI.appendReply("", S.drafts[i.id]))}</span></div>`).join("")}
        <div class="row-actions"><button class="primary" data-postall-confirm ${S.busy ? "disabled" : ""}>${S.busy ? "Posting…" : `Yes, post all ${items.length}`}</button>
        <button data-postall-cancel ${S.busy ? "disabled" : ""}>Cancel</button></div></div>`;
    }
    return `<div class="toolbar"><span class="sub grow">Replies not posted yet</span>
        <button class="primary" data-postall>Post all…</button></div>` +
      items.map((i) => `<div class="card clickable" data-open="${esc(i.id)}">
        <div class="top">${badges(i)}${who(i)}</div><div class="top">${loc(i)}</div>
        <div class="text short">${esc(i.title)}</div>
        <div class="draftline"><span class="col">Draft reply</span>${esc(S.drafts[i.id])}</div></div>`).join("");
  }

  function renderDetail(i) {
    if (!i) return "";
    const draft = S.drafts[i.id] || "";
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
      composer = `<textarea id="draft" data-id="${esc(i.id)}" placeholder="Type your reply to ${esc(AUD)}…">${esc(draft)}</textarea>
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

  // ---------- events ----------
  document.addEventListener("click", async (e) => {
    const t = e.target.closest("button, .card.clickable");
    if (!t || t.disabled) return;
    const d = t.dataset;
    if (d.goto) { e.stopPropagation(); const i = S.items.find((x) => x.id === d.goto); return Host.goTo(i.sheet, i.row).catch((er) => banner(esc(er.message), "err")); }
    if (d.view) { S.view = d.view; S.detail = null; S.confirming = null; S.batchConfirm = false; render(); return window.scrollTo(0, 0); }
    if (d.open) { S.detail = d.open; S.confirming = null; render(); return window.scrollTo(0, 0); }
    if (d.back !== undefined) { S.detail = null; S.confirming = null; return render(); }
    if (d.fc) {
      e.stopPropagation();
      if (S.fc[d.fc] === d.v) delete S.fc[d.fc]; else S.fc[d.fc] = d.v;
      store.set("fcStatus", S.fc);
      // Giving an item a status (other than "To do") counts as having reviewed it.
      const it = S.items.find((i) => i.id === d.fc);
      if (S.fc[d.fc] && d.v !== "todo" && it && it.change) return markReviewed([d.fc]);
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
    if (d.discard) { delete S.drafts[d.discard]; saveDrafts(); return render(); }
    if (t.id === "refresh") { S.confirming = null; return load(); }
    if (d.reload !== undefined) return load();
  });

  let saveTimer;
  document.addEventListener("input", (e) => {
    if (e.target.id === "draft") {
      S.drafts[e.target.dataset.id] = e.target.value;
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
  });

  document.addEventListener("change", (e) => {
    if (e.target.id === "sf") { S.stateFilter = e.target.value; render(); }
    if (e.target.id === "sort") { S.sort = e.target.value; localStorage.setItem("oi.v1.sort", S.sort); render(); }
    if (e.target.id === "target") { S.targets[S.detail] = e.target.value; store.set("targets", S.targets); render(); }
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
    S.drafts = store.get("drafts", {});
    S.targets = store.get("targets", {});
    S.posted = store.get("posted", {});
    S.fc = store.get("fcStatus", {});
    S.sort = localStorage.getItem("oi.v1.sort") || "newest";
    Host.onChange(onWorkbookChange);
    load();
  });

  function hashKey(s) {
    let h = 0;
    for (let i = 0; i < s.length; i++) h = (Math.imul(31, h) + s.charCodeAt(i)) | 0;
    return (h >>> 0).toString(36);
  }
})();
