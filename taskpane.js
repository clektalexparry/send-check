/*
 * Send Check – review panel.
 * Lists every attachment and recipient with a checkbox. Approve only
 * unlocks once all are ticked, and the approval is tied to exactly
 * these recipients and attachments.
 */

let currentDraft = null;

function el(tag, cls, text) {
  const e = document.createElement(tag);
  if (cls) e.className = cls;
  if (text !== undefined) e.textContent = text;
  return e;
}

function formatSize(bytes) {
  if (!bytes) return "";
  if (bytes < 1024 * 1024) return Math.max(1, Math.round(bytes / 1024)) + " KB";
  return (bytes / (1024 * 1024)).toFixed(1) + " MB";
}

function addRow(container, mainText, metaText, badge) {
  const row = el("label", "row");
  const box = document.createElement("input");
  box.type = "checkbox";
  box.addEventListener("change", updateButton);
  const text = el("div");
  const main = el("div", "main", mainText);
  if (badge) main.appendChild(el("span", "ext", badge));
  text.appendChild(main);
  if (metaText) text.appendChild(el("div", "meta", metaText));
  row.appendChild(box);
  row.appendChild(text);
  container.appendChild(row);
}

function allBoxes() {
  return Array.prototype.slice.call(document.querySelectorAll("input[type=checkbox]"));
}

function updateButton() {
  const boxes = allBoxes();
  const ticked = boxes.filter(function (b) { return b.checked; }).length;
  const btn = document.getElementById("approve");
  btn.disabled = boxes.length === 0 || ticked < boxes.length;
  btn.textContent = btn.disabled && boxes.length
    ? "Approve (" + ticked + " of " + boxes.length + " ticked)"
    : "Approve";
}

function setStatus(kind, text) {
  const s = document.getElementById("status");
  s.className = "status " + kind;
  s.textContent = text;
}

async function render() {
  currentDraft = await scReadDraft();

  const attBox = document.getElementById("attachments");
  const recBox = document.getElementById("recipients");
  attBox.innerHTML = "";
  recBox.innerHTML = "";

  if (currentDraft.attachments.length === 0) {
    attBox.appendChild(el("div", "none", "No attachments"));
  } else {
    currentDraft.attachments.forEach(function (a) {
      addRow(attBox, "📎 " + a.name, formatSize(a.size));
    });
  }

  document.getElementById("recipientsHeading").textContent =
    "Recipients" + (currentDraft.externalCount ? " (" + currentDraft.externalCount + " external)" : "");

  if (currentDraft.recipients.length === 0) {
    recBox.appendChild(el("div", "none", "No recipients yet"));
  } else {
    currentDraft.recipients.forEach(function (r) {
      addRow(recBox, r.kind + ": " + r.name, r.email, r.external ? "EXTERNAL" : "");
    });
  }

  // Show whether this exact email is already approved
  const approval = await scGetApproval();
  if (approval && approval === currentDraft.signature) {
    allBoxes().forEach(function (b) { b.checked = true; });
    setStatus("ok", "✓ Approved. Press Send in your email.");
  } else if (approval) {
    setStatus("warn", "Recipients or attachments changed since you approved — please re-check.");
  } else {
    document.getElementById("status").className = "status";
  }
  updateButton();
}

async function approve() {
  const btn = document.getElementById("approve");
  btn.disabled = true;
  // Re-read in case something changed while the panel was open
  const latest = await scReadDraft();
  if (latest.signature !== currentDraft.signature) {
    await render();
    setStatus("warn", "The email changed — please re-check the list.");
    return;
  }
  const ok = await scSetApproval(latest.signature);
  if (ok) {
    setStatus("ok", "✓ Approved. Now press Send in your email.");
  } else {
    setStatus("warn", "Couldn't save the approval. This version of Outlook may not support it.");
    btn.disabled = false;
  }
}

Office.onReady(function () {
  document.getElementById("approve").addEventListener("click", approve);

  // Re-draw (and void any approval) if recipients or attachments change
  const item = Office.context.mailbox.item;
  try {
    item.addHandlerAsync(Office.EventType.RecipientsChanged, render);
    item.addHandlerAsync(Office.EventType.AttachmentsChanged, render);
  } catch (e) { /* older Outlook: panel just won't auto-refresh */ }

  render();
});
