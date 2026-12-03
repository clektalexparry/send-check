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
