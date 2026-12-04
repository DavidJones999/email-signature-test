/*
 * Email Signature - event handler (OnNewMessageCompose)  v2 (diagnostic build)
 * Loaded directly by classic Outlook on Windows, and through autorunweb.html by
 * Outlook on the web, new Outlook for Windows and Outlook for Mac.
 *
 * v2 changes:
 *  - Office.onReady() is called so the web runtime finishes initialising.
 *  - Every step shows a short info bar on the email, so you can see what happened without F12.
 *  - Every step logs to the console with the prefix [EmailSignature].
 *  - event.completed() is always called, even after an error.
 *  - The "last ran" marker is saved after the signature, and never blocks it.
 */

var SIG_KEY = "capitecSignature";
var RUN_KEY = "capitecLastAutoRun";
var DEBUG_INFOBAR = false;   // set to false once testing is finished

function log(msg, obj) {
  try { console.log("[EmailSignature] " + msg, obj === undefined ? "" : obj); } catch (e) {}
}

function infobar(item, text, done) {
  if (!DEBUG_INFOBAR) { done && done(); return; }
  try {
    item.notificationMessages.replaceAsync("capitecSigDebug", {
      type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
      message: ("Signature add-in: " + text).substring(0, 150),
      icon: "Icon.16x16",
      persistent: false
    }, function (r) { if (r.status !== Office.AsyncResultStatus.Succeeded) log("infobar failed", r.error); done && done(); });
  } catch (e) { log("infobar threw", e); done && done(); }
}

function onNewMessageComposeHandler(event) {
  log("handler started");
  var completed = false;
  function complete() { if (!completed) { completed = true; log("event.completed"); event.completed(); } }
  var safety = setTimeout(complete, 20000);   // never leave the event hanging

  var item;
  try { item = Office.context.mailbox.item; } catch (e) { log("no item", e); complete(); return; }

  function markRun(result) {
    try {
      Office.context.roamingSettings.set(RUN_KEY, {
        at: new Date().toISOString(),
        platform: String(Office.context.platform || "unknown"),
        result: result
      });
      Office.context.roamingSettings.saveAsync(function (r) {
        log("run marker saved: " + r.status);
        clearTimeout(safety); complete();
      });
    } catch (e) { log("markRun threw", e); clearTimeout(safety); complete(); }
  }

  try {
    var sig = Office.context.roamingSettings.get(SIG_KEY);
    log("saved signature found: " + !!(sig && sig.longHtml));

    if (!sig || !sig.longHtml) {
      infobar(item, "no signature saved yet. Open Signature and select Save for new emails.", function () { markRun("no signature"); });
      return;
    }

    item.getComposeTypeAsync(function (r) {
      var isNew = r.status !== Office.AsyncResultStatus.Succeeded ||
                  r.value.composeType === Office.MailboxEnums.ComposeType.NewMail;
      log("compose type: " + (r.status === Office.AsyncResultStatus.Succeeded ? r.value.composeType : "unknown"));
      var html = isNew ? sig.longHtml : (sig.shortHtml || sig.longHtml);

      item.body.setSignatureAsync(html, { coercionType: Office.CoercionType.Html }, function (s) {
        if (s.status !== Office.AsyncResultStatus.Succeeded) {
          log("setSignatureAsync failed", s.error);
          infobar(item, "insert failed: " + (s.error && s.error.message), function () { markRun("insert failed"); });
          return;
        }
        log("signature inserted");
        item.disableClientSignatureAsync(function () {
          infobar(item, (isNew ? "long" : "short") + " signature inserted.", function () { markRun((isNew ? "long" : "short") + " inserted"); });
        });
      });
    });
  } catch (e) {
    log("handler threw", e);
    infobar(item, "error: " + (e && e.message), function () { markRun("error"); });
  }
}

// Let the web runtime finish initialising, and register the handler on ALL platforms.
Office.onReady(function (info) { log("Office ready", info); });
Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
log("handler registered");
