// /api/ask — provider-agnostic LLM proxy with automatic failover.
//
// Configure ANY provider via env vars; the proxy tries them in order and
// falls through to the next on a rate limit / error, so a single provider's
// limit never blocks the app. The browser never sees a key.
//
// Priority order (whichever are set):
//   1. Generic OpenAI-compatible:  LLM_BASE_URL + LLM_API_KEY + LLM_MODEL
//      (works for Groq, Cerebras, OpenRouter, DeepSeek, OpenAI, Together, ...)
//   2. Groq convenience:           GROQ_API_KEY (+ GROQ_MODEL)
//   3. Gemini (native format):     GEMINI_API_KEY (+ GEMINI_MODEL)
//
// To switch providers, just change the LLM_* trio — no code edits.
// Examples of the LLM_BASE_URL value:
//   Groq        https://api.groq.com/openai/v1
//   Cerebras    https://api.cerebras.ai/v1
//   OpenRouter  https://openrouter.ai/api/v1
//   DeepSeek    https://api.deepseek.com/v1
//   OpenAI      https://api.openai.com/v1

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

function buildChain() {
  const chain = [];
  if (process.env.LLM_API_KEY && process.env.LLM_BASE_URL) {
    chain.push({ kind: "openai", name: hostName(process.env.LLM_BASE_URL), base: process.env.LLM_BASE_URL.replace(/\/$/, ""), key: process.env.LLM_API_KEY, model: process.env.LLM_MODEL || "llama-3.3-70b-versatile" });
  }
  if (process.env.GROQ_API_KEY) {
    chain.push({ kind: "openai", name: "groq", base: "https://api.groq.com/openai/v1", key: process.env.GROQ_API_KEY, model: process.env.GROQ_MODEL || "llama-3.3-70b-versatile" });
  }
  if (process.env.GEMINI_API_KEY) {
    chain.push({ kind: "gemini", name: "gemini", key: process.env.GEMINI_API_KEY, model: process.env.GEMINI_MODEL || "gemini-2.5-flash" });
  }
  return chain;
}
function hostName(url) { try { return new URL(url).hostname.replace(/^api\./, "").split(".")[0]; } catch { return "llm"; } }

async function callOpenAI(p, system, messages) {
  const msgs = [];
  if (system) msgs.push({ role: "system", content: String(system) });
  for (const m of (messages || [])) msgs.push({ role: m.role === "assistant" ? "assistant" : "user", content: String(m.content ?? "") });
  const r = await fetch(`${p.base}/chat/completions`, {
    method: "POST",
    headers: { "Content-Type": "application/json", Authorization: `Bearer ${p.key}` },
    body: JSON.stringify({ model: p.model, messages: msgs, temperature: 0, max_tokens: 1500 }),
  });
  if (!r.ok) { const d = await r.text().catch(() => ""); const e = new Error(`${p.name} ${r.status}`); e.status = r.status; e.detail = d; throw e; }
  const data = await r.json();
  return (data.choices?.[0]?.message?.content || "").trim();
}

async function callGemini(p, system, messages) {
  const contents = (messages || []).map((m) => ({ role: m.role === "assistant" ? "model" : "user", parts: [{ text: String(m.content ?? "") }] }));
  const body = { contents, generationConfig: { temperature: 0, maxOutputTokens: 1500 } };
  if (system) body.system_instruction = { parts: [{ text: String(system) }] };
  const r = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/${p.model}:generateContent?key=${p.key}`, {
    method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body),
  });
  if (!r.ok) { const d = await r.text().catch(() => ""); const e = new Error(`gemini ${r.status}`); e.status = r.status; e.detail = d; throw e; }
  const data = await r.json();
  return (data.candidates?.[0]?.content?.parts || []).map((x) => x.text || "").join("").trim();
}

async function callOne(p, system, messages) {
  return p.kind === "gemini" ? callGemini(p, system, messages) : callOpenAI(p, system, messages);
}

export default async function handler(req, res) {
  if (req.method !== "POST") return res.status(405).json({ error: "Use POST." });
  const { system, messages } = req.body || {};
  const chain = buildChain();
  if (!chain.length) return res.status(500).json({ error: "No provider configured. Set LLM_* or GROQ_API_KEY or GEMINI_API_KEY." });

  let last = null;
  for (let i = 0; i < chain.length; i++) {
    const p = chain[i];
    const isLast = i === chain.length - 1;
    try {
      const text = await callOne(p, system, messages);
      return res.status(200).json({ text, provider: p.name });
    } catch (e) {
      last = e;
      // rate-limited or server error: fail over to the next provider immediately
      if ((e.status === 429 || e.status >= 500) && !isLast) continue;
      // last provider got a 429: one short backoff retry before giving up
      if (e.status === 429 && isLast) {
        await sleep(2500);
        try { const text = await callOne(p, system, messages); return res.status(200).json({ text, provider: p.name }); }
        catch (e2) { last = e2; }
      }
      if (!isLast) continue; // other errors: still try the next provider
    }
  }
  return res.status(last?.status || 500).json({ error: last?.message || "all providers failed", detail: last?.detail });
}