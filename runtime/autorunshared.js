/*
 * Email Signature - event handler (OnNewMessageCompose)
 *
 * Loaded by:
 *   - Classic Outlook on Windows: directly, as the JavaScript-only runtime (<Override> in the manifest)
 *   - Outlook on the web, new Outlook for Windows, Outlook for Mac: through runtime/autorunweb.html
 *
 * FIX: the handler is registered on EVERY platform. Do not wrap Office.actions.associate in a
 * platform check such as "if (Office.context.platform === Office.PlatformType.PC ...)", or the
 * handler is never registered on the web, new Outlook or Mac.
 */

var SIG_KEY = "capitecSignature";   // shared with taskpane.js
var RUN_KEY = "capitecLastAutoRun"; // diagnostics: last time the handler ran, and where

function onNewMessageComposeHandler(event) {
  var item = Office.context.mailbox.item;

  function finish() {
    try {
      Office.context.roamingSettings.set(RUN_KEY, {
        at: new Date().toISOString(),
        platform: String(Office.context.platform || "unknown")
      });
      Office.context.roamingSettings.saveAsync(function () { event.completed(); });
    } catch (e) {
      event.completed();
    }
  }

  try {
    // Roaming settings follow the user's mailbox, so they work on every Outlook client.
    // (localStorage does not: it is per browser/device and unavailable in classic Outlook's runtime.)
    var sig = Office.context.roamingSettings.get(SIG_KEY);

    if (!sig || !sig.longHtml) {
      item.notificationMessages.addAsync("capitecNoSignature", {
        type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
        message: "No signature saved yet. Open Signature on the ribbon and select Save for new emails.",
        icon: "Icon.16x16",
        persistent: false
      }, finish);
      return;
    }

    // Long signature for new emails, short one for replies and forwards.
    item.getComposeTypeAsync(function (r) {
      var isNew = r.status !== Office.AsyncResultStatus.Succeeded ||
                  r.value.composeType === Office.MailboxEnums.ComposeType.NewMail;
      var html = isNew ? sig.longHtml : (sig.shortHtml || sig.longHtml);

      item.body.setSignatureAsync(html, { coercionType: Office.CoercionType.Html }, function () {
        // Stop Outlook adding its own signature as well, so users don't get two.
        item.disableClientSignatureAsync(function () { finish(); });
      });
    });
  } catch (e) {
    console.error("onNewMessageComposeHandler failed", e);
    finish();
  }
}

// Register on ALL platforms (the fix).
Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
