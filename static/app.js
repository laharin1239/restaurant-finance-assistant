const form = document.querySelector("#chat-form");
const input = document.querySelector("#question");
const messages = document.querySelector("#messages");
const typing = document.querySelector("#typing");
const intro = document.querySelector("#intro");
const sendButton = document.querySelector(".send");

let context = {};
try {
  const saved = JSON.parse(localStorage.getItem("namma-oota-context") || "{}");
  if (saved && typeof saved === "object" && !Array.isArray(saved)) context = saved;
} catch {
  localStorage.removeItem("namma-oota-context");
}

function escapeHtml(value) {
  return String(value).replace(/[&<>"']/g, (character) => ({
    "&": "&amp;",
    "<": "&lt;",
    ">": "&gt;",
    '"': "&quot;",
    "'": "&#39;",
  })[character]);
}

function addUserMessage(text) {
  const node = document.createElement("div");
  node.className = "message user-message";
  node.textContent = text;
  messages.append(node);
}

function addAssistantMessage(answer, sources = [], evidence = []) {
  const bubble = document.createElement("div");
  bubble.className = "message assistant-message";
  const body = document.createElement("div");
  body.className = "answer-body";
  const lines = answer.split("\n");
  for (const line of lines) {
    if (!line.trim()) continue;
    const paragraph = document.createElement("p");
    const escaped = escapeHtml(line.trim());
    paragraph.innerHTML = escaped
      .replace(/\*\*(.+?)\*\*/g, "<strong>$1</strong>")
      .replace(/^- /, "");
    if (line.trim().startsWith("- ")) paragraph.className = "list-line";
    body.append(paragraph);
  }
  bubble.append(body);
  if (sources.length) {
    const list = document.createElement("div");
    list.className = "source-list";
    for (const source of sources) {
      const item = document.createElement("span");
      item.className = "source-pill";
      item.textContent = source;
      list.append(item);
    }
    bubble.append(list);
  }
  if (evidence.length) {
    const details = document.createElement("details");
    details.className = "evidence-details";
    const summary = document.createElement("summary");
    const recordCount = evidence.reduce((total, table) => total + table.rows.length, 0);
    summary.textContent = `Inspect calculations · ${recordCount} source records`;
    details.append(summary);
    for (const dataset of evidence) {
      const section = document.createElement("section");
      section.className = "evidence-section";
      const title = document.createElement("h3");
      title.textContent = dataset.title;
      section.append(title);
      const scroller = document.createElement("div");
      scroller.className = "evidence-scroll";
      const table = document.createElement("table");
      const head = document.createElement("thead");
      const headerRow = document.createElement("tr");
      for (const column of dataset.columns) {
        const cell = document.createElement("th");
        cell.scope = "col";
        cell.textContent = column;
        headerRow.append(cell);
      }
      head.append(headerRow);
      const bodyRows = document.createElement("tbody");
      for (const record of dataset.rows) {
        const row = document.createElement("tr");
        for (const value of record) {
          const cell = document.createElement("td");
          cell.textContent = value;
          row.append(cell);
        }
        bodyRows.append(row);
      }
      table.append(head, bodyRows);
      scroller.append(table);
      section.append(scroller);
      details.append(section);
    }
    bubble.append(details);
  }
  messages.append(bubble);
  bubble.scrollIntoView({ behavior: "smooth", block: "nearest" });
}

async function ask(question) {
  const text = question.trim();
  if (!text || sendButton.disabled) return;
  intro.hidden = true;
  addUserMessage(text);
  input.value = "";
  input.style.height = "auto";
  typing.hidden = false;
  sendButton.disabled = true;

  try {
    const response = await fetch("/api/chat", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ question: text, context }),
    });
    const result = await response.json();
    if (!response.ok) throw new Error(result.error || `Request failed (${response.status}).`);
    context = result.context || {};
    localStorage.setItem("namma-oota-context", JSON.stringify(context));
    addAssistantMessage(result.answer, result.sources, result.evidence);
  } catch (error) {
    addAssistantMessage(`I couldn't complete that request: ${error.message}`);
  } finally {
    typing.hidden = true;
    sendButton.disabled = false;
    input.focus();
  }
}

form.addEventListener("submit", (event) => {
  event.preventDefault();
  ask(input.value);
});

input.addEventListener("input", () => {
  input.style.height = "auto";
  input.style.height = `${Math.min(input.scrollHeight, 120)}px`;
});

input.addEventListener("keydown", (event) => {
  if (event.key === "Enter" && !event.shiftKey) {
    event.preventDefault();
    form.requestSubmit();
  }
});

document.querySelectorAll(".prompt").forEach((button) => {
  button.addEventListener("click", () => ask(button.dataset.question || ""));
});
