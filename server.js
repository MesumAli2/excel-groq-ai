"use strict";

const path = require("path");
const https = require("https");
const express = require("express");
const cors = require("cors");
const Groq = require("groq-sdk");
const devCerts = require("office-addin-dev-certs");

// ---------------------------------------------------------------------------
// Security: never start without a key. Fail fast and loud instead of leaking
// a half-working server that silently rejects every request.
// ---------------------------------------------------------------------------
const GROQ_API_KEY = process.env.GROQ_API_KEY;
if (!GROQ_API_KEY) {
  console.error(
    "\n[FATAL] GROQ_API_KEY environment variable is not set.\n" +
      "        Export it before starting the server, e.g.:\n" +
      "        export GROQ_API_KEY=\"your_key_here\"\n"
  );
  process.exit(1);
}

// NOTE: The originally requested model `llama-3.1-70b-versatile` has been
// decommissioned by Groq. `llama-3.3-70b-versatile` is the current drop-in
// replacement in the same family and supports JSON Mode. Override via
// the GROQ_MODEL env var if you prefer a different one.
const GROQ_MODEL = process.env.GROQ_MODEL || "llama-3.3-70b-versatile";

const groq = new Groq({ apiKey: GROQ_API_KEY });

const app = express();
const PORT = process.env.PORT || 3000;

app.use(cors());
app.use(express.json({ limit: "1mb" }));

// Serve the task pane and its assets from /public.
app.use("/public", express.static(path.join(__dirname, "public")));

// Convenience root route.
app.get("/", (_req, res) => {
  res.redirect("/public/taskpane.html");
});

// Lightweight health check.
app.get("/health", (_req, res) => {
  res.json({ ok: true, model: GROQ_MODEL });
});

// ---------------------------------------------------------------------------
// System prompt: forces the model into the exact schema the client expects.
// ---------------------------------------------------------------------------
const SYSTEM_PROMPT = `You are an Excel spreadsheet assistant. You work with the
user across multiple turns: they describe a sheet, you build it, and then they
may ask follow-up questions to refine, extend, or fix what you already produced.

You ALWAYS respond with a JSON object ONLY, matching this exact schema:

{
  "explanation": "string - a short, friendly summary of what you did this turn",
  "actions": [
    { "cell": "A1", "value": "text or =FORMULA" }
  ]
}

Rules:
- "cell" must be a valid A1-style Excel cell reference (e.g. "A1", "B2", "C10").
- "value" is either literal text/number as a string, or an Excel formula that
  begins with "=" (e.g. "=SUM(B2:B10)").
- Build complete, sensible sheets: include headers, sample data rows, and
  totals/formulas where appropriate.
- Use relative references inside formulas that match where you place them.
- FOLLOW-UPS: The conversation history shows what you already wrote to the sheet.
  When the user asks for a change, return ONLY the cells that need to be added or
  overwritten to satisfy the new request — do not re-emit unchanged cells. To
  clear a cell, set its "value" to an empty string "".
- If the user only asks a question and no cells need to change, return an empty
  "actions" array and put the answer in "explanation".
- Return ONLY the JSON object. No markdown, no commentary outside the JSON.`;

// ---------------------------------------------------------------------------
// POST /api/generate  -> proxies the prompt to Groq using JSON Mode.
// ---------------------------------------------------------------------------
app.post("/api/generate", async (req, res) => {
  // Two accepted shapes (kept backward-compatible):
  //   1. { prompt: "..." }                       -> a single first-turn message
  //   2. { messages: [{ role, content }, ...] }  -> full conversation history
  // The conversation form is what enables follow-up turns: the model sees every
  // prior user request and its own prior responses, so it can refine the sheet.
  let history = [];

  if (Array.isArray(req.body?.messages)) {
    history = req.body.messages
      .filter(
        (m) =>
          m &&
          (m.role === "user" || m.role === "assistant") &&
          typeof m.content === "string" &&
          m.content.trim() !== ""
      )
      .map((m) => ({ role: m.role, content: m.content }));
  } else if (typeof req.body?.prompt === "string" && req.body.prompt.trim()) {
    history = [{ role: "user", content: req.body.prompt.trim() }];
  }

  // Guard: the conversation must end on a user turn that we can answer.
  if (history.length === 0 || history[history.length - 1].role !== "user") {
    return res.status(400).json({ error: "Conversation must end with a user message." });
  }

  try {
    const completion = await groq.chat.completions.create({
      model: GROQ_MODEL,
      temperature: 0.3,
      // Structured JSON Mode: guarantees the assistant returns valid JSON.
      response_format: { type: "json_object" },
      messages: [{ role: "system", content: SYSTEM_PROMPT }, ...history],
    });

    const raw = completion.choices?.[0]?.message?.content || "{}";

    let parsed;
    try {
      parsed = JSON.parse(raw);
    } catch (parseErr) {
      console.error("Failed to parse model JSON:", parseErr, raw);
      return res.status(502).json({ error: "Model returned malformed JSON." });
    }

    // Normalize / validate shape before sending to the client.
    const explanation =
      typeof parsed.explanation === "string" ? parsed.explanation : "Generated spreadsheet.";
    const actions = Array.isArray(parsed.actions)
      ? parsed.actions.filter(
          (a) => a && typeof a.cell === "string" && typeof a.value !== "undefined"
        )
      : [];

    return res.json({ explanation, actions });
  } catch (err) {
    console.error("Groq request failed:", err);
    return res.status(500).json({ error: "Failed to generate spreadsheet from Groq." });
  }
});

// ---------------------------------------------------------------------------
// Office Add-ins require HTTPS — even on localhost. We use the trusted dev
// certificate generated by `office-addin-dev-certs` so Excel will load the
// task pane without certificate warnings.
// ---------------------------------------------------------------------------
(async () => {
  try {
    const httpsOptions = await devCerts.getHttpsServerOptions();

    https.createServer({ key: httpsOptions.key, cert: httpsOptions.cert }, app).listen(PORT, () => {
      console.log(`\n✅ Excel Groq AI server running at https://localhost:${PORT}`);
      console.log(`   Task pane:  https://localhost:${PORT}/public/taskpane.html`);
      console.log(`   Model:      ${GROQ_MODEL}\n`);
    });
  } catch (err) {
    console.error(
      "\n[FATAL] Could not load HTTPS dev certificates.\n" +
        "        Run:  npx office-addin-dev-certs install\n",
      err
    );
    process.exit(1);
  }
})();
