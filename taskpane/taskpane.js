/* Email Signature - task pane */
var SIG_KEY = "capitecSignature";
var RUN_KEY = "capitecLastAutoRun";
var FORM_KEY = "capitecSignatureForm";

// Image and address details. Logo must be on a public HTTPS URL; replace with Capitec's real assets.
var HOST = new URL("..", window.location.href).href;          // site root, e.g. https://host/
var LOGO_URL = HOST + "assets/logo.png";
var LOCATIONS = {
  "Sandton Campus": "142 West St, Sandown, Sandton, Johannesburg 2196 · P.O. Box 782699, Sandton"
  // Add other offices here: "Name": "Address"
};

var fields = ["name", "title", "dept", "email", "phone", "mobile"];
var toggles = { name: "useName", title: "useTitle", dept: "useDept", email: "useEmail", phone: "usePhone", mobile: "useMobile" };

function $(id) { return document.getElementById(id); }
function esc(s) { return String(s || "").replace(/[&<>"]/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]; }); }
function val(f) { return $(toggles[f]).checked ? $(f).value.trim() : ""; }

function buildLong() {
  var s = '<div style="font-family:Arial,sans-serif;font-size:10pt;color:#003366">';
  if (val("name"))   s += "<b>" + esc(val("name")) + "</b><br>";
  if (val("title"))  s += esc(val("title")) + "<br>";
  if (val("dept"))   s += esc(val("dept")) + "<br>";
  if (val("email"))  s += esc(val("email")) + "<br>";
  if (val("phone"))  s += "<b>T</b> " + esc(val("phone")) + "<br>";
  if (val("mobile")) s += "<b>M</b> " + esc(val("mobile")) + "<br>";
  s += '<table cellpadding="0" cellspacing="0" style="margin-top:8px;background:#f2f2f2"><tr>' +
       '<td style="padding:10px"><img src="' + LOGO_URL + '" alt="Capitec" width="240"></td>' +
       '<td style="padding:10px;font-size:7pt;color:#333">' + esc(LOCATIONS[$("location").value] || "") + "</td>" +
       "</tr></table></div>";
  return s;
}

function buildShort() {
  var s = '<div style="font-family:Arial,sans-serif;font-size:10pt;color:#003366">';
  if (val("name"))  s += "<b>" + esc(val("name")) + "</b><br>";
  if (val("title")) s += esc(val("title")) + "<br>";
  if (val("dept"))  s += esc(val("dept")) + "<br>";
  return s + "</div>";
}

function refresh() {
  $("longPreview").innerHTML = buildLong();
  $("shortPreview").innerHTML = buildShort();
}

function showLastRun(prefix) {
  var run = Office.context.roamingSettings.get(RUN_KEY);
  $("status").textContent = (prefix ? prefix + "\n" : "") + "Auto-insert check: " +
    (run ? "last ran " + new Date(run.at).toLocaleString() + " (" + run.platform + ")" + (run.result ? " - " + run.result : "") : "never run yet.");
}

function save() {
  var rs = Office.context.roamingSettings;
  var form = { location: $("location").value };
  fields.forEach(function (f) { form[f] = $(f).value; form[toggles[f]] = $(toggles[f]).checked; });
  rs.set(FORM_KEY, form);
  rs.set(SIG_KEY, { longHtml: buildLong(), shortHtml: buildShort(), savedAt: new Date().toISOString() });
  rs.saveAsync(function (r) {
    showLastRun(r.status === Office.AsyncResultStatus.Succeeded
      ? "Saved. New emails will get this signature automatically."
      : "Save failed: " + r.error.message);
  });
}

function insertNow() {
  var item = Office.context.mailbox.item;
  item.getComposeTypeAsync(function (r) {
    var isNew = r.status !== Office.AsyncResultStatus.Succeeded ||
                r.value.composeType === Office.MailboxEnums.ComposeType.NewMail;
    item.body.setSignatureAsync(isNew ? buildLong() : buildShort(), { coercionType: Office.CoercionType.Html }, function (res) {
      showLastRun(res.status === Office.AsyncResultStatus.Succeeded ? "Signature inserted." : "Insert failed: " + res.error.message);
    });
  });
}

Office.onReady(function () {
  Object.keys(LOCATIONS).forEach(function (n) {
    var o = document.createElement("option"); o.value = o.textContent = n; $("location").appendChild(o);
  });

  var form = Office.context.roamingSettings.get(FORM_KEY);
  var profile = Office.context.mailbox.userProfile;
  fields.forEach(function (f) { if (form) { $(f).value = form[f] || ""; $(toggles[f]).checked = !!form[toggles[f]]; } });
  if (!form) { $("name").value = profile.displayName; $("email").value = profile.emailAddress; }
  if (form && form.location) $("location").value = form.location;

  document.querySelectorAll("input,select").forEach(function (el) { el.addEventListener("input", refresh); el.addEventListener("change", refresh); });
  $("save").onclick = save;
  $("insert").onclick = insertNow;
  refresh();
  showLastRun();
});
