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
