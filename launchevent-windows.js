/*
 * Send Check – shared helpers used by both the send check and the review panel.
 */

// ---- Settings -------------------------------------------------
// true  = only check emails going outside your company
const ONLY_WHEN_EXTERNAL = false;
// true  = only check emails that have attachments
const ONLY_WHEN_ATTACHMENTS = true;
// ---------------------------------------------------------------

const APPROVAL_KEY = "sendCheckApproval";

function scGetAsync(getter) {
  return new Promise(function (resolve) {
    try {
      getter(function (result) {
        resolve(result.status === Office.AsyncResultStatus.Succeeded ? result.value : null);
      });
    } catch (e) {
      resolve(null);
    }
  });
}

function scDomainOf(email) {
  const at = (email || "").lastIndexOf("@");
  return at >= 0 ? email.slice(at + 1).toLowerCase() : "";
}

// Reads the current draft: recipients, real (non-inline) attachments, external count
async function scReadDraft() {
  const item = Office.context.mailbox.item;
  const myDomain = scDomainOf(Office.context.mailbox.userProfile.emailAddress);

  const results = await Promise.all([
    scGetAsync(function (cb) { item.to.getAsync(cb); }),
    scGetAsync(function (cb) { item.cc.getAsync(cb); }),
    scGetAsync(function (cb) { item.bcc.getAsync(cb); }),
    scGetAsync(function (cb) { item.getAttachmentsAsync(cb); })
  ]);

  const recipients = [];
  [["To", results[0]], ["Cc", results[1]], ["Bcc", results[2]]].forEach(function (pair) {
    (pair[1] || []).forEach(function (r) {
      const email = (r.emailAddress || "").toLowerCase();
      recipients.push({
        kind: pair[0],
        name: r.displayName || email,
        email: email,
        external: !!myDomain && scDomainOf(email) !== myDomain
      });
    });
  });

  const attachments = (results[3] || [])
    .filter(function (a) { return !a.isInline; })
    .map(function (a) { return { name: a.name, size: a.size || 0 }; });

  // A fingerprint of exactly what's being sent. If anything changes, approval is void.
  const signature = JSON.stringify({
    r: recipients.map(function (r) { return r.kind + ":" + r.email; }).sort(),
    a: attachments.map(function (a) { return a.name + ":" + a.size; }).sort()
  });

  return {
    recipients: recipients,
    attachments: attachments,
    externalCount: recipients.filter(function (r) { return r.external; }).length,
    signature: signature
  };
}

function scNeedsCheck(draft) {
  if (ONLY_WHEN_EXTERNAL && draft.externalCount === 0) return false;
  if (ONLY_WHEN_ATTACHMENTS && draft.attachments.length === 0) return false;
  return true;
}

function scHasSessionData() {
  return !!(Office.context.mailbox.item && Office.context.mailbox.item.sessionData);
}

function scGetApproval() {
  if (!scHasSessionData()) return Promise.resolve(null);
  return scGetAsync(function (cb) {
    Office.context.mailbox.item.sessionData.getAsync(APPROVAL_KEY, cb);
  });
}

function scSetApproval(value) {
  return new Promise(function (resolve) {
    if (!scHasSessionData()) { resolve(false); return; }
    Office.context.mailbox.item.sessionData.setAsync(APPROVAL_KEY, value, function (r) {
      resolve(r.status === Office.AsyncResultStatus.Succeeded);
    });
  });
}
/*
 * Send Check – runs every time you press Send.
 * The email is blocked until you've ticked every recipient and
 * attachment in the Send Check panel and clicked Approve.
 * Nothing leaves your computer: no server, no AI.
 * Settings are in shared.js.
 */

async function onMessageSendHandler(originalEvent) {
  // Always give Outlook exactly one answer, and never leave it waiting
  let done = false;
  const event = {
    completed: function (options) {
      if (done) return;
      done = true;
      originalEvent.completed(options);
    }
  };
  setTimeout(function () {
    event.completed({
      allowEvent: false,
      errorMessage: "Send Check timed out. Please check the recipients and attachments yourself, then try again."
    });
  }, 10000);

  try {
    const draft = await scReadDraft();

    if (!scNeedsCheck(draft)) { event.completed({ allowEvent: true }); return; }

    // Already approved, and nothing has changed since? Let it go.
    const approval = await scGetApproval();
    if (approval && approval === draft.signature) {
      event.completed({ allowEvent: true });
      return;
    }

    const message = approval
      ? "The recipients or attachments changed after you approved. Click Review and approve again, then press Send."
      : "Review required: tick each recipient and attachment in Send Check, click Approve, then press Send again.";

    const options = { allowEvent: false, errorMessage: message };

    if (!scHasSessionData()) {
      // This Outlook can't remember approvals, so fall back to Send Anyway / Don't Send
      options.errorMessage = "Check before sending — ATTACHMENTS: " +
        (draft.attachments.map(function (a) { return a.name; }).join(" | ") || "none") +
        "  —  RECIPIENTS: " + (draft.recipients.map(function (r) { return r.email; }).join(", ") || "none");
      options.errorMessage = options.errorMessage.slice(0, 500);
      if (Office.context.requirements.isSetSupported("Mailbox", "1.14")) {
        options.sendModeOverride = Office.MailboxEnums.SendModeOverride.PromptUser;
      }
    } else if (Office.context.requirements.isSetSupported("Mailbox", "1.14")) {
      // Adds a "Review" button to the pop-up that opens the Send Check panel
      options.cancelLabel = "Review";
      options.commandId = "sendCheckReviewButton";
    }

    event.completed(options);
  } catch (e) {
    event.completed({
      allowEvent: false,
      errorMessage: "Send Check couldn't read this email. Please check the recipients and attachments yourself."
    });
  }
}

// Tell Office.js the add-in has loaded (required on Mac, web and new Outlook)
Office.onReady(function () {});

// Register the handler with Outlook (name must match the manifest)
Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
