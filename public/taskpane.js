/* global Office, Excel */
"use strict";

// Point at the local Express backend that proxies to Groq.
const API_ENDPOINT = "https://localhost:3000/api/generate";

Office.onReady((info) => {
  // Only wire up the UI when we're actually hosted inside Excel.
  if (info.host !== Office.HostType.Excel) {
    return;
  }

  const promptEl = document.getElementById("prompt");
  const buttonEl = document.getElementById("generate");
  const statusEl = document.getElementById("status");
  const explanationEl = document.getElementById("explanation");
  const explanationTextEl = document.getElementById("explanation-text");

  function setStatus(message, isError) {
    statusEl.textContent = message || "";
    statusEl.classList.toggle("error", Boolean(isError));
  }

  function showExplanation(text) {
    explanationTextEl.textContent = text;
    explanationEl.classList.add("visible");
  }

  buttonEl.addEventListener("click", async () => {
    const prompt = promptEl.value.trim();
    if (!prompt) {
      setStatus("Please enter a prompt first.", true);
      return;
    }

    buttonEl.disabled = true;
    explanationEl.classList.remove("visible");
    setStatus("Generating…");

    try {
      // 1. Ask our backend (which proxies to Groq) for structured actions.
      const response = await fetch(API_ENDPOINT, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ prompt }),
      });

      if (!response.ok) {
        const errBody = await response.json().catch(() => ({}));
        throw new Error(errBody.error || `Request failed (${response.status}).`);
      }

      const data = await response.json();
      const actions = Array.isArray(data.actions) ? data.actions : [];

      if (actions.length === 0) {
        setStatus("The model returned no cells to write.", true);
        return;
      }

      // 2. Apply the actions onto the worksheet grid.
      await applyActions(actions);

      // 3. Surface the model's explanation to the user.
      showExplanation(data.explanation || "Spreadsheet generated.");
      setStatus(`Done — wrote ${actions.length} cell(s).`);
    } catch (err) {
      console.error(err);
      setStatus(err.message || "Something went wrong.", true);
    } finally {
      buttonEl.disabled = false;
    }
  });
});

/**
 * Loop through the directives and write each into its target cell.
 * Values starting with "=" are applied as formulas; everything else as a
 * literal value.
 *
 * @param {Array<{cell: string, value: string}>} actions
 */
async function applyActions(actions) {
  await Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getActiveWorksheet();

    actions.forEach((action) => {
      if (!action || typeof action.cell !== "string") {
        return;
      }

      const range = sheet.getRange(action.cell);
      const value = action.value;

      // Detect Excel formulas vs. literal values.
      if (typeof value === "string" && value.trim().startsWith("=")) {
        range.formulas = [[value]];
      } else {
        range.values = [[value]];
      }
    });

    // Tidy up: auto-fit the used range so output is readable.
    sheet.getUsedRange().format.autofitColumns();

    await context.sync();
  });
}
