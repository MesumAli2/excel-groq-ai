/* global Office, Excel */
"use strict";

// Point at the local Express backend that proxies the request to the AI model.
const API_ENDPOINT = "https://localhost:3000/api/generate";

Office.onReady((info) => {
  // Only wire up the UI when we're actually hosted inside Excel.
  if (info.host !== Office.HostType.Excel) {
    return;
  }

  const promptEl = document.getElementById("prompt");
  const sendEl = document.getElementById("send");
  const newChatEl = document.getElementById("new-chat");
  const threadEl = document.getElementById("thread");
  const emptyStateEl = document.getElementById("empty-state");

  // The running conversation. Each entry is { role: "user"|"assistant", content }.
  // Assistant content is the raw JSON it returned, so on the next turn the model
  // can see exactly what it already wrote to the sheet and refine from there.
  let conversation = [];
  let busy = false;

  // ---- Rendering helpers --------------------------------------------------

  function scrollToBottom() {
    threadEl.scrollTop = threadEl.scrollHeight;
  }

  function hideEmptyState() {
    if (emptyStateEl) emptyStateEl.style.display = "none";
  }

  function addBubble(text, kind) {
    hideEmptyState();
    const el = document.createElement("div");
    el.className = `msg ${kind}`;
    el.textContent = text;
    threadEl.appendChild(el);
    scrollToBottom();
    return el;
  }

  // Animated "typing" indicator that matches the design's bouncing dots.
  function addThinking() {
    hideEmptyState();
    const el = document.createElement("div");
    el.className = "thinking-dots";
    el.innerHTML = "<span></span><span></span><span></span>";
    threadEl.appendChild(el);
    scrollToBottom();
    return el;
  }

  function addAssistantBubble(explanation, cellCount) {
    hideEmptyState();
    const el = document.createElement("div");
    el.className = "msg assistant";
    el.textContent = explanation;
    if (cellCount > 0) {
      const meta = document.createElement("div");
      meta.className = "meta";
      meta.textContent = `Wrote ${cellCount} cell${cellCount === 1 ? "" : "s"} to the sheet.`;
      el.appendChild(meta);
    }
    threadEl.appendChild(el);
    scrollToBottom();
  }

  // ---- Send a turn --------------------------------------------------------

  async function sendTurn() {
    const prompt = promptEl.value.trim();
    if (!prompt || busy) {
      return;
    }

    busy = true;
    sendEl.disabled = true;
    promptEl.value = "";

    // Show + record the user's message.
    addBubble(prompt, "user");
    conversation.push({ role: "user", content: prompt });

    const thinkingEl = addThinking();

    try {
      const response = await fetch(API_ENDPOINT, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ messages: conversation }),
      });

      if (!response.ok) {
        const errBody = await response.json().catch(() => ({}));
        throw new Error(errBody.error || `Request failed (${response.status}).`);
      }

      const data = await response.json();
      const actions = Array.isArray(data.actions) ? data.actions : [];
      const explanation = data.explanation || "Done.";

      // Apply any cell changes to the worksheet.
      if (actions.length > 0) {
        await applyActions(actions);
      }

      thinkingEl.remove();
      addAssistantBubble(explanation, actions.length);

      // Record the assistant turn so the next follow-up has full context.
      conversation.push({
        role: "assistant",
        content: JSON.stringify({ explanation, actions }),
      });
    } catch (err) {
      console.error(err);
      thinkingEl.remove();
      addBubble(err.message || "Something went wrong.", "error");
      // Roll back the user turn so they can retry cleanly.
      conversation.pop();
    } finally {
      busy = false;
      sendEl.disabled = false;
      promptEl.focus();
    }
  }

  // ---- Wiring -------------------------------------------------------------

  sendEl.addEventListener("click", sendTurn);

  // Empty-state suggestion chips: drop the prompt into the composer and send.
  document.querySelectorAll(".suggestion").forEach((btn) => {
    btn.addEventListener("click", () => {
      if (busy) return;
      promptEl.value = btn.getAttribute("data-prompt") || "";
      sendTurn();
    });
  });

  // Enter sends; Shift+Enter inserts a newline.
  promptEl.addEventListener("keydown", (e) => {
    if (e.key === "Enter" && !e.shiftKey) {
      e.preventDefault();
      sendTurn();
    }
  });

  newChatEl.addEventListener("click", () => {
    conversation = [];
    threadEl.innerHTML = "";
    if (emptyStateEl) {
      threadEl.appendChild(emptyStateEl);
      emptyStateEl.style.display = "";
    }
    promptEl.focus();
  });

  promptEl.focus();
});

/**
 * Loop through the directives and write each into its target cell.
 * Values starting with "=" are applied as formulas; everything else as a
 * literal value. An empty string clears the cell.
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
