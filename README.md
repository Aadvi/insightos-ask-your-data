# InsightOS — Ask your data (Gemini, free tier)

A spreadsheet Q&A chatbot. Upload Excel/CSV files, ask questions in plain English,
and get answers grounded in read-only queries run against your data. The model call
is proxied through a serverless function so your API key never reaches the browser.

## What you need
- Node 18+ and a GitHub account
- A free Google Gemini API key — get one at https://aistudio.google.com
  (sign in → **Get API key** → **Create API key**; no credit card)

## Project layout
```
.
├─ api/ask.js        serverless proxy (holds the key, calls Gemini)
├─ src/
│  ├─ App.jsx        the whole app (UI + parsing + query engine + agent loop)
│  └─ main.jsx       React entry
├─ index.html
├─ package.json
├─ vite.config.js
├─ .env.example      copy to .env and add your key
└─ .gitignore
```

## Run locally
```bash
npm install
cp .env.example .env        # then paste your key into .env
```
The frontend alone:
```bash
npm run dev                 # UI at http://localhost:5173 (but /api/ask won't run)
```
To run the UI **and** the /api/ask function together locally, use the Vercel CLI:
```bash
npm i -g vercel
vercel dev                  # serves both the app and the function
```

## Deploy to Vercel (free Hobby tier)
1. Push this folder to a new GitHub repo.
2. Go to https://vercel.com → **Add New → Project** → import the repo.
3. Framework preset: **Vite** (auto-detected). No build settings to change.
4. Under **Settings → Environment Variables**, add:
   - `GEMINI_API_KEY` = your key
   - (optional) `GEMINI_MODEL` = `gemini-2.5-flash`
5. **Deploy.** The `api/` folder is auto-detected as a serverless function.

Cloudflare Pages and Netlify work the same way (set the same env var; on Netlify
put the function under `netlify/functions/` instead of `api/`).

## Good to know
- **Free-tier limits:** Gemini Flash free tier is ~1,500 requests/day and ~15 req/min.
  Each user question may trigger a few model calls (the agent loop), so heavy traffic
  will hit the rate limit. Fine for demos and low volume.
- **Privacy:** free-tier prompts may be used to improve Google's models. Don't send
  sensitive data through the free tier in production — use a billing-enabled key or
  self-host (Ollama) for private data.
- **Timeouts:** keep serverless function duration reasonable; the Vercel Hobby tier
  caps function execution, and the agent's multiple round-trips add up.
- The in-browser SQL engine and file parsing run client-side; only the model call
  goes through the server.

## Swapping models / providers
All provider logic lives in `api/ask.js`. To switch to Groq or OpenRouter, change the
URL, headers, and request shape there — the frontend and `/api/ask` contract
(`{ system, messages } -> { text }`) stay the same.
