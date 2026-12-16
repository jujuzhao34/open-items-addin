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

  // ---------- AI drafts (opt-in) ----------
  let sdkPromise = null;
  function sdk() {
    if (!sdkPromise) sdkPromise = import("https://esm.sh/@anthropic-ai/sdk").then((m) => m.default || m.Anthropic);
    return sdkPromise;
  }

  async function aiDraft(item, { apiKey, auditor, client }) {
    if (!apiKey) throw new Error("Add an Anthropic API key in Settings to use AI drafts.");
    const Anthropic = await sdk();
    const anthropic = new Anthropic({ apiKey, dangerouslyAllowBrowser: true });
    const examples = rank(item, { limit: 6, excludeRef: item.ref });
    const prompt = [
      `You draft short replies from the ${client} finance team to their external auditor (${auditor}) on an audit "open items" request list.`,
      `Write the reply to the request below in the same voice and style as the team's past replies (examples follow).`,
      `Rules: 1-3 sentences, plain text, no greeting or sign-off, no "${client} m/d:" prefix (it is added automatically).`,
      `Do not invent facts, dates, amounts, file names or locations. Where a specific detail is needed, write a placeholder in square brackets, e.g. [folder name] or [date].`,
      `If the request repeats something already answered in the existing ${client} comments, say so briefly.`,
      "",
      "REQUEST",
      `Fund: ${item.fund || "-"}`,
      `Area: ${item.topic || "-"}`,
      `Request: ${item.title}`,
      item.aud && item.aud !== item.title ? `${auditor} comments: ${item.aud}` : "",
      item.cli ? `Existing ${client} comments: ${item.cli}` : "",
      "",
      "PAST REPLIES TO SIMILAR REQUESTS",
      ...(examples.length ? examples.map((e, n) => `${n + 1}. Request: ${e.q}\n   Reply: ${e.a}`) : ["(none yet)"]),
      "",
      "Reply with only the draft text.",
    ].filter((l) => l !== null).join("\n");

    let resp;
    try {
      resp = await anthropic.beta.messages.create({
        model: "claude-opus-5-5",
        max_tokens: 2000,
        output_config: { effort: "low" },
        betas: ["server-side-fallback-2026-07-01"],
        fallbacks: "default",
        messages: [{ role: "user", content: prompt }],
      });
    } catch (e) {
      if (e instanceof Anthropic.AuthenticationError) throw new Error("The Anthropic API key was rejected. Check it in Settings.");
      if (e instanceof Anthropic.RateLimitError) throw new Error("Anthropic rate limit reached. Try again in a minute.");
      if (e instanceof Anthropic.APIConnectionError) throw new Error("Couldn't reach Anthropic. Check the internet connection.");
      if (e instanceof Anthropic.APIError) throw new Error(`Anthropic API error ${e.status || ""}: ${e.message}`);
      throw e;
    }
    if (resp.stop_reason === "refusal") throw new Error("The AI declined to draft this one. Use a suggestion or write it manually.");
    return resp.content.filter((b) => b.type === "text").map((b) => b.text).join("").trim();
  }

  return { STRONG, learn, harvest, forget, count, rank, cleanResponse, aiDraft };
})();
