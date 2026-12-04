/* Email Signature - task pane (v3)
 * - Campus list with GPS coordinates is read from campuses.json (same folder), so it can be edited without code changes.
 * - Signature and form are saved to the user's mailbox (roaming settings), so the same signature is used in
 *   Outlook on the web, new Outlook, classic Outlook and Outlook for Mac.
 */
var SIG_KEY = "capitecSignature";
var RUN_KEY = "capitecLastAutoRun";
var FORM_KEY = "capitecSignatureForm";

var HOST = new URL("..", window.location.href).href;          // site root, e.g. https://host/
var LOGO_URL = HOST + "assets/logo.png";   // replace assets/logo.png with Capitec's logo (same file name)
var LOGO_WIDTH = 240;                         // logo width in pixels; height scales automatically

// Used only if campuses.json cannot be loaded.
var CAMPUSES = [
  {
    "name": "Century City Campus",
    "gps": "33°53'05.5\" S 18°31'04.9\" E",
    "lines": [
      "64 Century Boulevard, Century City, Cape Town, 7441",
      "Century City, Cape Town, 7441"
    ]
  },
  {
    "name": "Johannesburg Campus",
    "gps": "26°12'65.4\" S 28°2'30.8\" E",
    "lines": [
      "60 Main Street, Johannesburg",
      "PO Box 12451, Die Boord, Stellenbosch 7613"
    ]
  },
  {
    "name": "MRF Umhlanga",
    "gps": "29°44'14.5\" S 31°03'36.3\" E",
    "lines": [
      "19 Crewkerne Place, Corner of Keynsham Drive & Umhlanga Rocks Drive, Umhlanga, Durban",
      "19 Crewkerne Place, Corner of Keynsham Drive & Umhlanga Rocks Drive, Umhlanga, Durban, 4320"
    ]
  },
  {
    "name": "Sandton Campus",
    "gps": "26°6'20.271\" S 28°3'21.218\" E",
    "lines": [
      "142 West St, Sandown, Sandton",
      "Sandown Johannesburg 2196 P.O. Box 782699, Sandton"
    ]
  },
  {
    "name": "Stellenbosch Campus",
    "gps": "33°57'54.7\" S 18°49'50.9\" E",
    "lines": [
      "5 Neutron Road, Techno Park, Stellenbosch 7600",
      "PO Box 12451, Die Boord, Stellenbosch 7613"
    ]
  }
];

var fields = ["name", "title", "dept", "email", "phone", "mobile"];
var toggles = { name: "useName", title: "useTitle", dept: "useDept", email: "useEmail", phone: "usePhone", mobile: "useMobile" };

function $(id) { return document.getElementById(id); }
function esc(s) { return String(s || "").replace(/[&<>"]/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]; }); }
function val(f) { return $(toggles[f]).checked ? $(f).value.trim() : ""; }
function campus() {
  var n = $("location").value;
  for (var i = 0; i < CAMPUSES.length; i++) if (CAMPUSES[i].name === n) return CAMPUSES[i];
  return { name: "", gps: "", lines: [] };   // "Choose your location"
}
function platformName() {
  try { return String(Office.context.diagnostics.platform || Office.context.platform || "unknown"); } catch (e) { return "unknown"; }
}

function campusBlock(c) {
  var s = "";
  if (c.gps) s += "<b>GPS</b>&nbsp; " + esc(c.gps) + "<br>";
  (c.lines || []).forEach(function (l) { s += esc(l) + "<br>"; });
  return s;
}

function buildLong() {
  var c = campus();
  var s = '<div style="font-family:Arial,sans-serif;font-size:10pt;color:#003366">';
  if (val("name"))   s += "<b>" + esc(val("name")) + "</b><br>";
  if (val("title"))  s += esc(val("title")) + "<br>";
  if (val("dept"))   s += esc(val("dept")) + "<br>";
  if (val("email"))  s += esc(val("email")) + "<br>";
  if (val("phone"))  s += "<b>T</b> " + esc(val("phone")) + "<br>";
  if (val("mobile")) s += "<b>M</b> " + esc(val("mobile")) + "<br>";
  // Full-width banner: logo on the far left, GPS and address on the far right. Stretches with the message window.
  s += '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%" ' +
         'style="width:100%;margin-top:8px;background:#f2f2f2;border-collapse:collapse;mso-table-lspace:0;mso-table-rspace:0">' +
       '<tr>' +
         '<td align="left" valign="middle" style="padding:12px 16px;text-align:left">' +
           '<img src="' + LOGO_URL + '" alt="Capitec" width="' + LOGO_WIDTH + '" style="display:block;width:' + LOGO_WIDTH + 'px;max-width:100%;height:auto;border:0">' +
         '</td>' +
         '<td align="right" valign="middle" style="padding:12px 16px;text-align:right;font-family:Arial,sans-serif;font-size:7pt;line-height:1.5;color:#333;white-space:nowrap">' +
           campusBlock(c) +
         '</td>' +
       '</tr></table></div>';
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
  var c = campus();
  $("campusInfo").textContent = [c.gps ? "GPS " + c.gps : ""].concat(c.lines || []).filter(Boolean).join("\n");
  $("longPreview").innerHTML = buildLong();
  $("shortPreview").innerHTML = buildShort();
}

function showSaved() {
  var sig = Office.context.roamingSettings.get(SIG_KEY);
  $("savedInfo").textContent = sig && sig.savedAt
    ? "Signature in your mailbox: saved " + new Date(sig.savedAt).toLocaleString() + (sig.savedFrom ? " from " + sig.savedFrom : "") + "."
    : "No signature saved in your mailbox yet.";
}

function showLastRun(prefix) {
  var run = Office.context.roamingSettings.get(RUN_KEY);
  $("status").textContent = (prefix ? prefix + "\n" : "") + "Auto-insert check: " +
    (run ? "last ran " + new Date(run.at).toLocaleString() + " (" + run.platform + ")" + (run.result ? " - " + run.result : "") : "never run yet.");
  showSaved();
}

function save() {
  var rs = Office.context.roamingSettings;
  var form = { location: $("location").value };
  fields.forEach(function (f) { form[f] = $(f).value; form[toggles[f]] = $(toggles[f]).checked; });
  var now = new Date().toISOString();
  rs.set(FORM_KEY, form);
  rs.set(SIG_KEY, { longHtml: buildLong(), shortHtml: buildShort(), savedAt: now, savedFrom: platformName() });
  rs.saveAsync(function (r) {
    showLastRun(r.status === Office.AsyncResultStatus.Succeeded
      ? "Saved to your mailbox. New emails in every Outlook will get this signature."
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

function copySignature() {
  var html = buildLong();
  function fallback() {
    var d = document.createElement("div"); d.innerHTML = html; d.style.position = "fixed"; d.style.left = "-9999px";
    document.body.appendChild(d);
    var r = document.createRange(); r.selectNodeContents(d);
    var sel = window.getSelection(); sel.removeAllRanges(); sel.addRange(r);
    var ok = false; try { ok = document.execCommand("copy"); } catch (e) {}
    sel.removeAllRanges(); document.body.removeChild(d);
    showLastRun(ok ? "Signature copied. Paste it into Outlook's signature settings if you want it there too." : "Copy failed. Select the preview and press Ctrl+C.");
  }
  try {
    if (navigator.clipboard && window.ClipboardItem) {
      navigator.clipboard.write([new ClipboardItem({
        "text/html": new Blob([html], { type: "text/html" }),
        "text/plain": new Blob([$("longPreview").innerText], { type: "text/plain" })
      })]).then(function () { showLastRun("Signature copied."); }, fallback);
    } else { fallback(); }
  } catch (e) { fallback(); }
}

function loadCampuses(done) {
  fetch("campuses.json", { cache: "no-store" })
    .then(function (r) { return r.ok ? r.json() : null; })
    .then(function (j) { if (j && j.campuses && j.campuses.length) CAMPUSES = j.campuses; done(); })
    .catch(function () { done(); });
}

Office.onReady(function () {
  loadCampuses(function () {
    var ph = document.createElement("option"); ph.value = ""; ph.textContent = "Choose your location"; $("location").appendChild(ph);
    CAMPUSES.forEach(function (c) {
      var o = document.createElement("option"); o.value = o.textContent = c.name; $("location").appendChild(o);
    });

    var form = Office.context.roamingSettings.get(FORM_KEY);
    var profile = Office.context.mailbox.userProfile;
    fields.forEach(function (f) { if (form) { $(f).value = form[f] || ""; $(toggles[f]).checked = !!form[toggles[f]]; } });
    if (!form) { $("name").value = profile.displayName; $("email").value = profile.emailAddress; }
    if (form && form.location) $("location").value = form.location;

    document.querySelectorAll("input,select").forEach(function (el) { el.addEventListener("input", refresh); el.addEventListener("change", refresh); });
    $("save").onclick = save;
    $("insert").onclick = insertNow;
    $("copy").onclick = copySignature;
    refresh();
    showLastRun();
  });
});
