/*
 * Send Check – runs every time you press Send.
 * Shows the recipients and attachment names; you choose
 * "Send Anyway" or "Don't Send". Nothing leaves your computer:
 * no server, no AI, no data sent anywhere.
 */

// ---- Settings -------------------------------------------------
// true  = only show the review when an email goes outside your domain
// false = show it for every email
const ONLY_WHEN_EXTERNAL = false;
// true  = only show the review when there are attachments
const ONLY_WHEN_ATTACHMENTS = false;
// ---------------------------------------------------------------

// Outlook limits the pop-up text to 500 characters
const MAX_LEN = 500;

function getAsyncValue(getter) {
  return new Promise(function (resolve) {
    try {
      getter(function (result) {
        resolve(result.status === Office.AsyncResultStatus.Succeeded ? result.value : []);
      });
    } catch (e) {
      resolve([]);
    }
  });
}

function domainOf(email) {
  const at = (email || "").lastIndexOf("@");
  return at >= 0 ? email.slice(at + 1).toLowerCase() : "";
}

function truncate(text, max) {
  return text.length <= max ? text : text.slice(0, max - 12) + "\n…(more)";
}

async function onMessageSendHandler(originalEvent) {
  // Make sure Outlook always gets exactly one answer, and never waits forever
  let done = false;
  const event = {
    completed: function (options) {
      if (done) return;
      done = true;
      originalEvent.completed(options);
    }
  };
  setTimeout(function () {
    event.completed({ allowEvent: false, errorMessage: "Send Check timed out reading this email. Please check the recipients and attachments yourself." });
  }, 10000);

  try {
    const item = Office.context.mailbox.item;
    const myDomain = domainOf(Office.context.mailbox.userProfile.emailAddress);

    const [to, cc, bcc, attachments] = await Promise.all([
      getAsyncValue(function (cb) { item.to.getAsync(cb); }),
      getAsyncValue(function (cb) { item.cc.getAsync(cb); }),
      getAsyncValue(function (cb) { item.bcc.getAsync(cb); }),
      getAsyncValue(function (cb) { item.getAttachmentsAsync(cb); })
    ]);

    let externalCount = 0;
    function formatList(label, list) {
      return list.map(function (r) {
        const email = (r.emailAddress || "").toLowerCase();
        const isExternal = myDomain && domainOf(email) !== myDomain;
        if (isExternal) externalCount++;
        const name = r.displayName && r.displayName.toLowerCase() !== email ? r.displayName + " " : "";
        return "- " + label + ": " + name + "(" + email + ")" + (isExternal ? " ⚠️ EXTERNAL" : "");
      });
    }

    const recipientLines = []
      .concat(formatList("To", to))
      .concat(formatList("Cc", cc))
      .concat(formatList("Bcc", bcc));

    // Ignore images embedded in the body (e.g. signature logos)
    const files = attachments.filter(function (a) { return !a.isInline; });
    const attachmentLines = files.map(function (a) { return "- 📎 " + a.name; });

    if (ONLY_WHEN_EXTERNAL && externalCount === 0) { event.completed({ allowEvent: true }); return; }
    if (ONLY_WHEN_ATTACHMENTS && files.length === 0) { event.completed({ allowEvent: true }); return; }

    const recipients = recipientLines.join("\n") || "- (none)";
    const atts = attachmentLines.join("\n") || "- (no attachments)";

    const useMarkdown = Office.context.requirements.isSetSupported("Mailbox", "1.15");

    let message;
    if (useMarkdown) {
      // Attachments go first so they never get cut off by the 500-character limit
      const head = "**Attachments:**\n" + atts + "\n\n**Recipients" +
        (externalCount ? " (" + externalCount + " external)" : "") + ":**\n";
      message = head + truncate(recipients, Math.max(60, MAX_LEN - head.length));
      message = truncate(message, MAX_LEN);
      event.completed({ allowEvent: false, errorMessage: "Check the recipients and attachments.", errorMessageMarkdown: message });
    } else {
      // Older Outlook versions show plain text on one line
      message = "ATTACHMENTS: " + (files.map(function (a) { return a.name; }).join(" | ") || "none") +
        "  —  RECIPIENTS: " + ([].concat(to, cc, bcc).map(function (r) { return r.emailAddress; }).join(", ") || "none");
      event.completed({ allowEvent: false, errorMessage: truncate(message, MAX_LEN) });
    }
  } catch (e) {
    // If anything goes wrong, still ask rather than silently sending
    event.completed({ allowEvent: false, errorMessage: "Send Check couldn't read this email. Please check the recipients and attachments yourself." });
  }
}

// Tell Office.js the add-in has loaded (required on Mac, web and new Outlook)
Office.onReady(function () {});

// Register the handler with Outlook (name must match the manifest)
Office.actions.associate("onMessageSendHandler", onMessageSendHandler);