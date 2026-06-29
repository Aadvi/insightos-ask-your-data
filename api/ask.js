// /api/ask — serverless proxy (Vercel/Netlify-style Node function).
// Holds the Gemini API key server-side and translates the app's
// Anthropic-style { system, messages } payload into Gemini's format.
// The browser never sees the key.

const MODEL = process.env.GEMINI_MODEL || "gemini-2.5-flash";

export default async function handler(req, res) {
  if (req.method !== "POST") {
    return res.status(405).json({ error: "Use POST." });
  }
  const key = process.env.GEMINI_API_KEY;
  if (!key) {
    return res.status(500).json({ error: "GEMINI_API_KEY is not set on the server." });
  }

  try {
    const { system, messages } = req.body || {};

    // Gemini uses roles "user" and "model" (assistant -> model),
    // alternating, starting with user. The app's loop already alternates.
    const contents = (Array.isArray(messages) ? messages : []).map((m) => ({
      role: m.role === "assistant" ? "model" : "user",
      parts: [{ text: String(m.content ?? "") }],
    }));

    const body = {
      contents,
      generationConfig: { temperature: 0, maxOutputTokens: 1500 },
    };
    if (system) body.system_instruction = { parts: [{ text: String(system) }] };

    const url = `https://generativelanguage.googleapis.com/v1beta/models/${MODEL}:generateContent?key=${key}`;
    const r = await fetch(url, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(body),
    });

    if (!r.ok) {
      const detail = await r.text().catch(() => "");
      return res.status(r.status).json({ error: `Gemini error ${r.status}`, detail });
    }

    const data = await r.json();
    const text = (data.candidates?.[0]?.content?.parts || [])
      .map((p) => p.text || "")
      .join("")
      .trim();

    return res.status(200).json({ text });
  } catch (e) {
    return res.status(500).json({ error: e.message || "proxy failed" });
  }
}
