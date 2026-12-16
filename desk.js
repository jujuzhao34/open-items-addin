/* Pop-out Claude workspace. Gets its data from the Open Items panel and sends typed drafts back.
   Works as an Office dialog (Excel) or, in tests, as a window.open() child using postMessage. */
(() => {
  const $ = (id) => document.getElementById(id);
  const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  let D = null, chunks = [], showContext = false, connected = false;

  const send = (obj) => {
    const text = JSON.stringify(obj);
    if (window.Office && Office.context && Office.context.ui && Office.context.ui.messageParent) Office.context.ui.messageParent(text);
    else if (window.opener) window.opener.postMessage({ oiDesk: text }, "*");
  };
  function receive(text) {
    let m; try { m = JSON.parse(text); } catch (e) { return; }
    if (m.t !== "chunk") return;
    if (m.k === 0) chunks = [];
    chunks[m.k] = m.s;
    if (chunks.filter((x) => x !== undefined).length === m.n) {
      try { D = JSON.parse(chunks.join("")); } catch (e) { return; }
      connected = true;
      if (!document.activeElement || document.activeElement.tagName !== "TEXTAREA") render();
      else $("meta").textContent = metaLine();
    }
  }

  const metaLine = () => D ? `${D.title} · ${D.items.length} request${D.items.length === 1 ? "" : "s"} · drafts save to the Open Items panel as you type` : "";

  function card(i, n, total) {
    const label = `${n} of ${total}`;
    return `<section class="card desk-item" aria-label="Request ${label}">
      <div class="top"><b>Request ${label}</b>${i.badge ? `<span class="badge b-new">${esc(i.badge)}</span>` : ""}</div>
      <div class="kv">Location: ${esc(i.sheet)}, row ${i.row}</div>
      ${i.fund ? `<div class="kv">Fund: ${esc(i.fund)}</div>` : ""}${i.topic ? `<div class="kv">Topic: ${esc(i.topic)}</div>` : ""}
      ${i.status ? `<div class="kv">Status: ${esc(i.status)}</div>` : ""}${i.date ? `<div class="kv">Date: ${esc(i.date)}</div>` : ""}
      <div class="kh">Request</div><div class="kb">${esc(i.request)}</div>
      ${i.aud ? `<div class="kh">${esc(D.auditor)} comments</div><div class="kb">${esc(i.aud)}</div>` : ""}
      ${i.cli ? `<div class="kh">Existing ${esc(D.client)} comments</div><div class="kb">${esc(i.cli)}</div>` : ""}
      ${i.changed ? `<div class="kh">What just changed</div><div class="kb">${esc(i.changed)}</div>` : ""}
      ${i.facts ? `<div class="kh">Key facts from the team</div><div class="kb">${esc(i.facts)}</div>` : ""}
      <label class="kh" for="d-${n}">Draft reply for request ${label}</label>
      <textarea id="d-${n}" class="desk-draft" data-id="${esc(i.id)}" data-t="draft" aria-label="Draft reply for request ${label}" placeholder="Reply to ${esc(D.auditor)}…">${esc(i.draft)}</textarea>
      <label class="kh" for="n-${n}">Notes for reviewer for request ${label} (to-dos and things to confirm)</label>
      <textarea id="n-${n}" class="desk-notes" data-id="${esc(i.id)}" data-t="notes" aria-label="Notes for reviewer for request ${label}">${esc(i.notes)}</textarea>
      <div class="sub" data-saved="${esc(i.id)}">${i.draft.trim() ? "Saved to the panel" : ""}</div>
    </section>`;
  }

  function render() {
    if (!D) return;
    $("meta").textContent = metaLine();
    const total = D.items.length;
    const sm = D.summary || {};
    const list = (arr) => arr && arr.length ? `<ul style="margin:4px 0 0;padding-left:18px">${arr.map((l) => `<li>${esc(l)}</li>`).join("")}</ul>` : "";
    const update = sm.first
      ? `<div class="body">First time this workbook is tracked, so there's no earlier review to compare with. Requests dated in the last 14 days (${(sm.lines || []).length}):</div>${list(sm.lines)}`
      : `<div class="body">Since the last review (${esc(sm.since)}): <b>${(sm.requests || []).length}</b> new request${(sm.requests || []).length === 1 ? "" : "s"} or follow-up${(sm.requests || []).length === 1 ? "" : "s"}, <b>${(sm.other || []).length}</b> other change${(sm.other || []).length === 1 ? "" : "s"}${sm.removed ? `, ${sm.removed} row(s) removed` : ""}. ${sm.open} items not closed.</div>
         ${(sm.requests || []).length ? `<div class="kh">New requests and follow-ups</div>${list(sm.requests)}` : ""}
         ${(sm.other || []).length ? `<div class="kh">Other changes (status, edits)</div>${list(sm.other)}` : ""}
         ${sm.mine ? `<div class="kh">${esc(D.client)}'s own status</div><div class="body">${Object.entries(sm.mine).map(([k, v]) => `${esc(k)}: ${v}`).join(" · ")}</div>` : ""}`;
    $("main").innerHTML = `
      <section class="section" aria-label="Today's update"><h3>Today's update</h3>${update}</section>
      <div class="section desk-intro"><h3>How to use this window</h3>
        <div class="body">Open Claude in Chrome on this window, paste the prompt below and press Enter. Claude types a draft and notes for each request; they save to the Open Items panel in Excel. Nothing is posted: review and post from the panel's <b>Drafts</b> tab.</div>
        <div class="row-actions"><button class="primary" id="copy">Copy prompt</button><span class="sub" id="copied"></span></div>
        <pre class="prompt">${esc(D.prompt)}</pre></div>
      <section class="section" aria-label="Instructions for Claude"><h3>Instructions for Claude</h3><pre class="prompt">${esc(D.rules)}
- Write the reply in the "Draft reply" box, and the to-dos, things to confirm and your confidence (high / medium / low) in the "Notes for reviewer" box.
- Never edit the spreadsheet and never click Post. The team posts the replies.</pre></section>
      <section class="section" aria-label="Team notes"><h3>Team notes</h3><div class="body" style="white-space:pre-wrap">${D.notes.trim() ? esc(D.notes) : `<span class="sub">None yet. Add standing facts in the panel's Settings (⚙).</span>`}</div></section>
      ${total ? D.items.map((i, n) => card(i, n + 1, total)).join("") : `<div class="empty">No requests to draft. Change the list in the panel's Claude tab.</div>`}
      ${total ? `<div class="sub" style="margin:10px 0">End of the list. Review and post the drafts from the panel's Drafts tab in Excel.</div>` : ""}
      <section class="section" aria-label="Full list for context">
        <div class="row-actions" style="margin-top:0"><button id="ctx">${showContext ? "Hide the full list" : "Show the full list"}</button><span class="sub">Every row on every tab, as text, for context.</span></div>
        ${showContext ? `<pre class="prompt" style="max-height:none">${esc(D.context)}</pre>` : ""}
      </section>`;
  }

  const timers = {};
  document.addEventListener("input", (e) => {
    const t = e.target; if (!t.dataset || !t.dataset.t || !D) return;
    const item = D.items.find((x) => x.id === t.dataset.id); if (item) item[t.dataset.t === "draft" ? "draft" : "notes"] = t.value;
    const key = t.dataset.t + t.dataset.id;
    clearTimeout(timers[key]);
    timers[key] = setTimeout(() => {
      send({ t: t.dataset.t, id: t.dataset.id, text: t.value });
      const sv = document.querySelector(`[data-saved="${CSS.escape(t.dataset.id)}"]`); if (sv) sv.textContent = item && item.draft.trim() ? "Saved to the panel" : "";
    }, 300);
  });
  document.addEventListener("click", (e) => {
    if (e.target.id === "ctx") { showContext = !showContext; render(); }
    if (e.target.id === "copy") {
      const text = document.querySelector("pre.prompt").textContent;
      const done = () => { $("copied").textContent = "Copied."; };
      (navigator.clipboard ? navigator.clipboard.writeText(text) : Promise.reject()).then(done, () => {
        const ta = document.createElement("textarea"); ta.value = text; document.body.appendChild(ta); ta.select();
        try { document.execCommand("copy"); done(); } catch (er) { /* manual copy */ } ta.remove();
      });
    }
  });
  window.addEventListener("message", (e) => { if (e.data && e.data.oiDeskParent) receive(e.data.oiDeskParent); });

  const start = () => {
    send({ t: "ready" });
    setTimeout(() => { if (!connected) $("meta").textContent = "Couldn't reach the Open Items panel. Close this window and click “Open workspace window” in the panel again."; }, 8000);
  };
  if (window.Office && Office.onReady) Office.onReady(() => {
    if (Office.context && Office.context.ui && Office.context.ui.addHandlerAsync)
      Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, (arg) => receive(arg.message), start);
    else start();
  });
  else start();
})();
