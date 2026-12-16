/*
 * Suggested responses.
 *  - Library: past (request -> response) pairs, kept in this computer's add-in storage.
 *  - Local suggestions: closest past responses by text similarity (nothing leaves Excel).
 *  - AI drafts (opt-in): Claude writes a draft using the request + similar past replies.
 */
const Suggest = (() => {
  const LIB_KEY = "oi.v1.library";
  const MAX_LIB = 3000;

  // ---------- library ----------
  function load() { try { return JSON.parse(localStorage.getItem(LIB_KEY)) || []; } catch (e) { return []; } }
  function save(lib) { localStorage.setItem(LIB_KEY, JSON.stringify(lib.slice(-MAX_LIB))); }

  /** Remove "FC 11/17:"-style stamps and dates so the reply reads as reusable text. */
  function cleanResponse(text, clientLabel) {
    const label = (clientLabel || "").replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    const stamp = new RegExp(`^\\s*(${label ? label + "|" : ""}fc)?\\s*\\d{1,2}/\\d{1,2}(/\\d{2,4})?\\s*[:\\-–]\\s*`, "i");
    return text.split("\n").map((l) => l.replace(stamp, "").trim()).filter(Boolean).join("\n").slice(0, 800);
  }

  /** Add pairs to the library (deduplicated). entries: [{q, a, fund, topic, src, ref}] */
  function learn(entries) {
    const lib = load();
    const seen = new Set(lib.map((e) => e.q + "\u0000" + e.a));
    let added = 0;
    for (const e of entries) {
      if (!e.q || !e.a) continue;
      if (e.a.replace(/https?:\/\/\S+/g, "").replace(/[\s\W]/g, "").length < 3) continue; // link-only or empty
      const k = e.q + "\u0000" + e.a;
      if (seen.has(k)) continue;
      seen.add(k);
      lib.push({ ...e, at: new Date().toISOString() });
      added++;
    }
    if (added) save(lib);
    return added;
  }

  /** Harvest pairs from the parsed items of the open workbook. */
  function harvest(items, docName, docKey, clientLabel) {
    return learn(items.filter((i) => i.cli && i.title && i.reqText).map((i) => ({
      q: i.title, a: cleanResponse(i.cli, clientLabel), fund: i.fund, topic: i.topic,
      src: docName, ref: docKey + "::" + i.id,
    })));
  }

  function forget() { localStorage.removeItem(LIB_KEY); }
  function count() { return load().length; }

  // ---------- similarity ----------
  const STOP = new Set(("a an the of for to and or in on at by with from as is are was were be been this that these those it its " +
    "please provide could you we us our your any all if have has had do does did can will would should may might there their " +
    "noted note per such also than then them they which what when where who whom how into over under up down out about " +
    "kindly share help understand following mentioned below above").split(" "));
  function stem(w) { return w.replace(/(ings|ing|ed|es|s)$/, "") || w; }
  function tokens(text) {
    return (text || "").toLowerCase().replace(/https?:\/\/\S+/g, " ").match(/[a-z0-9']+/g)?.filter((w) => w.length > 1 && !STOP.has(w)).map(stem) || [];
  }

  const STRONG = 0.6; // same request asked again; safe to pre-fill as a draft
  function rank(item, { limit = 3, excludeRef, min = 0.25 } = {}) {
    const lib = load().filter((e) => e.ref !== excludeRef);
    if (!lib.length) return [];
    const docs = lib.map((e) => tokens(`${e.q} ${e.topic || ""}`));
    const df = {};
    docs.forEach((d) => new Set(d).forEach((t) => { df[t] = (df[t] || 0) + 1; }));
    const N = docs.length;
    const vec = (toks) => {
      const tf = {};
      toks.forEach((t) => { tf[t] = (tf[t] || 0) + 1; });
      const v = {};
      let norm = 0;
      for (const [t, n] of Object.entries(tf)) { const w = n * Math.log(1 + N / (df[t] || 1)); v[t] = w; norm += w * w; }
      return [v, Math.sqrt(norm) || 1];
    };
    const query = `${item.title} ${item.topic || ""} ${item.change && item.change.type === "auditor" ? item.aud : ""}`;
    const [qv, qn] = vec(tokens(query));
    const scored = lib.map((e, idx) => {
      const [dv, dn] = vec(docs[idx]);
      let dot = 0;
      for (const [t, w] of Object.entries(qv)) if (dv[t]) dot += w * dv[t];
      let score = dot / (qn * dn);
      if (item.topic && e.topic && item.topic.toLowerCase() === e.topic.toLowerCase()) score += 0.12;
      if (item.fund && e.fund && item.fund === e.fund) score += 0.03;
      return { ...e, score };
    }).filter((e) => e.score >= min).sort((a, b) => b.score - a.score);
    const out = [], seenA = new Set();
    for (const e of scored) {
      const k = e.a.toLowerCase();
      if (seenA.has(k)) continue;
      seenA.add(k); out.push(e);
      if (out.length >= limit) break;
    }
    return out;
  }

  // ---------- Claude drafts (opt-in) ----------
  let sdkPromise = null;
  function sdk() {
    if (!sdkPromise) sdkPromise = import("https://esm.sh/@anthropic-ai/sdk").then((m) => m.default || m.Anthropic);
    return sdkPromise;
  }

  const DRAFT_SCHEMA = {
    type: "object",
    additionalProperties: false,
    required: ["reply", "before_posting", "questions", "confidence"],
    properties: {
      reply: { type: "string", description: "The reply text to post, without any date/initials prefix." },
      before_posting: { type: "array", items: { type: "string" }, description: "Concrete things the team must do or attach before posting (e.g. upload a file). Empty if none." },
      questions: { type: "array", items: { type: "string" }, description: "Facts the team must confirm because they are not in the workbook, notes or key facts. Empty if none." },
      confidence: { type: "string", enum: ["high", "medium", "low"] },
    },
  };

  /** Compact, deterministic text version of every request in the workbook (cached across drafts). */
  function workbookContext(items, { auditor, client }) {
    const cut = (t, n) => (t && t.length > n ? t.slice(0, n) + "…" : t || "");
    const bySheet = {};
    for (const i of items) (bySheet[i.sheet] = bySheet[i.sheet] || []).push(i);
    return Object.entries(bySheet).map(([sheet, list]) => `## ${sheet}\n` + list.sort((a, b) => a.row - b.row).map((i) =>
      [`[row ${i.row}]`, i.fund && `Fund: ${i.fund}`, i.topic && `Topic: ${i.topic}`, i.date && `Date: ${i.date}`, i.status && `Status: ${i.status}`,
        `Request: ${cut(i.title, 500)}`,
        i.aud && i.aud !== i.title && `${auditor}: ${cut(i.aud, 500)}`,
        i.cli && `${client}: ${cut(i.cli, 500)}`].filter(Boolean).join(" | ")).join("\n")).join("\n\n");
  }

  /** Drafting rules shared by the API path and by Claude in Chrome (shown in the panel's Claude tab). */
  function rules({ auditor, client }) {
    return [
      `You help the ${client} finance team answer their external auditor (${auditor}) on an audit "open items" request list kept in a shared Excel workbook.`,
      `You draft the ${client} team's reply to one request at a time. The team reviews every draft before it is posted into the workbook.`,
      "",
      "How to write the reply:",
      `- Write as the ${client} team, to ${auditor}: brief, factual, polite, the way an accountant writes in a shared tracker. Usually 1-3 sentences. No greeting or sign-off, and no "${client} m/d:" prefix (added automatically).`,
      "- Use only facts from the workbook, the team notes and the key facts provided. Never invent dates, amounts, file names, folder names or people.",
      "- When a specific fact is needed but unknown, put a short placeholder in square brackets, e.g. [folder name], and list what must be confirmed.",
      "- If the workbook shows the request was already answered or supported (on this row or another row/tab), say so and point to where.",
      `- If ${auditor} is following up on an earlier ${client} reply, answer the follow-up specifically.`,
      "- List actions the team must take before posting (e.g. upload the bank statements) separately from the reply.",
      "- confidence: high = the reply only uses facts you were given; medium = it has placeholders or assumptions; low = you could not tell what is needed.",
    ].join("\n");
  }

  async function aiDraft(item, { apiKey, auditor, client, items, notes, facts }) {
    if (!apiKey) throw new Error("Add an Anthropic API key in Settings to use Claude drafts.");
    const Anthropic = await sdk();
    const anthropic = new Anthropic({ apiKey, dangerouslyAllowBrowser: true });
    const examples = rank(item, { limit: 6, excludeRef: item.ref, min: 0.15 });

    // Stable part first (cached): role, rules, team notes, the whole list.
    const system = [
      { type: "text", text: rules({ auditor, client }) },
      { type: "text", text: `TEAM NOTES (standing facts from the ${client} team)\n${(notes || "").trim() || "(none)"}` },
      { type: "text", text: `THE FULL OPEN ITEMS LIST (all tabs, current state)\n\n${workbookContext(items, { auditor, client })}`, cache_control: { type: "ephemeral" } },
    ];
    const user = [
      `Draft the ${client} reply for this request.`,
      "",
      `Location: ${item.sheet}, row ${item.row}`,
      `Fund: ${item.fund || "-"}`,
      `Topic: ${item.topic || "-"}`,
      `Status: ${item.status || "-"}`,
      `Request: ${item.title}`,
      item.aud && item.aud !== item.title ? `${auditor} comments: ${item.aud}` : "",
      item.cli ? `Existing ${client} comments: ${item.cli}` : "",
      item.change && item.change.details.length ? `What just changed: ${item.change.details.map((d) => `${d.column}: "${d.before}" -> "${d.after}"`).join("; ")}` : "",
      "",
      `KEY FACTS FROM THE TEAM FOR THIS REPLY: ${(facts || "").trim() || "(none given)"}`,
      "",
      "Past replies to similar requests (for tone and wording only; they may be about different items):",
      ...(examples.length ? examples.map((e, n) => `${n + 1}. Request: ${e.q}\n   Reply: ${e.a}`) : ["(none)"]),
    ].filter((l) => l !== "").join("\n");

    let resp;
    try {
      resp = await anthropic.beta.messages.create({
        model: "claude-opus-5-5",
        max_tokens: 8000,
        output_config: { effort: "medium", format: { type: "json_schema", schema: DRAFT_SCHEMA } },
        betas: ["server-side-fallback-2026-07-01"],
        fallbacks: "default",
        system,
        messages: [{ role: "user", content: user }],
      });
    } catch (e) {
      if (e instanceof Anthropic.AuthenticationError) throw new Error("The Anthropic API key was rejected. Check it in Settings.");
      if (e instanceof Anthropic.PermissionDeniedError) throw new Error("This Anthropic API key isn't allowed to use this model.");
      if (e instanceof Anthropic.RateLimitError) throw new Error("Anthropic rate limit reached. Try again in a minute.");
      if (e instanceof Anthropic.APIConnectionError) throw new Error("Couldn't reach Anthropic. Check the internet connection.");
      if (e instanceof Anthropic.APIError) throw new Error(`Anthropic API error ${e.status || ""}: ${e.message}`);
      throw e;
    }
    if (resp.stop_reason === "refusal") throw new Error("Claude declined to draft this one. Write it manually.");
    if (resp.stop_reason === "max_tokens") throw new Error("Claude's answer was cut off. Try again.");
    const text = resp.content.filter((b) => b.type === "text").map((b) => b.text).join("");
    let out;
    try { out = JSON.parse(text); } catch (e) { throw new Error("Claude's answer couldn't be read. Try again."); }
    if (typeof out.reply !== "string" || !Array.isArray(out.before_posting) || !Array.isArray(out.questions)) throw new Error("Claude's answer was incomplete. Try again.");
    return { reply: out.reply.trim(), todo: out.before_posting, questions: out.questions, confidence: out.confidence, usage: resp.usage };
  }

  return { STRONG, learn, harvest, forget, count, rank, cleanResponse, aiDraft, workbookContext, rules };
})();
