/* MPC Service Request - Outlook add-in
 * The PM fills this in after Service Dispatch sets up the call, and it
 * builds the email to the Service Tech in the standard MPC template.
 * =====================================================================
 * SETTINGS - everything that changes lives in this block.
 * ===================================================================== */
var CC_EMAILS    = [];                 // e.g. ["dispatch@mpcmech.com"] to copy someone on every request
var SUBJECT_LINE = "Service";          // call type and job are added after it
var SHOW_DRAFT_NOTE = false;

/* The form, top to bottom.
 *   { section: "Heading" }   starts a section (form heading + email heading with bullets)
 *   Field keys:
 *     id        unique name (letters only)
 *     label     what the user sees (also used in the email)
 *     type      "text" | "email" | "date" | "select" | "textarea" | "checkbox"
 *     required  true / false
 *     options   choices (select only)
 *     half      true = sits beside the next half field
 *     rows      textarea height
 *     role      "techName" | "techEmail" | "callType" | "jobNo" | "jobName" | "pcAccess"
 *     inBody    false = not listed in the email body
 */
var YES_NO = ["Yes", "No"];
var FIELDS = [
  { section: "Service Tech" },
  { id: "techName",  label: "Tech name",  type: "text",  required: true, half: true, role: "techName", inBody: false },
  { id: "techEmail", label: "Tech email", type: "email", required: true, half: true, role: "techEmail", inBody: false },
  { id: "callType",  label: "Call type",  type: "select", required: true, role: "callType", inBody: false,
    options: ["Equipment startup", "Service call", "Warranty", "Owner training", "Other"] },

  { section: "Job" },
  { id: "jobNo",   label: "MPC Job No.", type: "text", required: true, half: true, role: "jobNo", placeholder: "C25037" },
  { id: "jobName", label: "Job name",    type: "text", required: false, half: true, role: "jobName", placeholder: "AOC Cardio" },
  { id: "address", label: "Address",     type: "textarea", rows: 2, required: true },

  { section: "MPC Trade Foreman" },
  { id: "foremanSM",    label: "SM",    type: "text", required: false, placeholder: "Name, phone" },
  { id: "foremanPF",    label: "PF",    type: "text", required: false, placeholder: "Name, phone" },
  { id: "foremanPlumb", label: "Plumb", type: "text", required: false, placeholder: "Name, phone" },

  { section: "Customer Contact" },
  { id: "customer", label: "Customer contact", type: "text", required: false, hint: "if available/needed", placeholder: "Name, phone" },

  { section: "Scope" },
  { id: "serviceDate", label: "Requested service date", type: "date", required: false, half: true },
  { id: "duration",    label: "Duration",               type: "text", required: false, half: true, placeholder: "e.g. 4 hours, 2 days" },
  { id: "scope",     label: "Scope",                 type: "textarea", rows: 2, required: true, placeholder: "Equipment startup, service call on equipment, etc." },
  { id: "equipment", label: "Equipment tag & location", type: "textarea", rows: 2, required: true, placeholder: "Tag on the schedule and where it is" },

  { section: "Information" },
  { id: "sequence",   label: "Startup sequence",          type: "textarea", rows: 2, required: false },
  { id: "factory",    label: "Factory startup",           type: "text",     required: false, placeholder: "Who / when" },
  { id: "paperwork",  label: "Paperwork / startup reports", type: "textarea", rows: 2, required: false },
  { id: "site",       label: "Site requirements",         type: "textarea", rows: 2, required: false, placeholder: "Safety check-ins, Minte required, etc." },
  { id: "schedule",   label: "Schedule dates",            type: "textarea", rows: 2, required: false },
  { id: "tabStart",   label: "Test and balance start",    type: "date",     required: false },

  { section: "Owner Training" },
  { id: "trainingWhen",  label: "When",                  type: "text",   required: false, placeholder: "Date / time" },
  { id: "signIn",        label: "Sign-in form required?", type: "select", required: false, half: true, options: YES_NO },
  { id: "video",         label: "Video taping required?", type: "select", required: false, half: true, options: YES_NO },

  { section: "Equipment Labeling" },
  { id: "labeling", label: "Equipment labeling ID required?", type: "select", required: false, options: YES_NO },

  { section: "Before you send" },
  { id: "pcAccess", label: "My Project Coordinator is giving the tech SharePoint / Teams access", type: "checkbox", role: "pcAccess", inBody: false }
];
/* ===================================================================== */

var DAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
var INPUTS = FIELDS.filter(function (f) { return f.id; });

function $(id) { return document.getElementById(id); }
function val(id) {
  var el = $(id);
  if (!el) return "";
  if (el.type === "checkbox") return el.checked ? "yes" : "";
  return el.value.trim();
}
function byRole(role) { return INPUTS.filter(function (f) { return f.role === role; })[0]; }
function roleVal(role) { var f = byRole(role); return f ? displayValue(f) : ""; }

function esc(s) {
  return String(s)
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;").replace(/\r?\n/g, "<br>");
}

function formatDate(iso) {
  var p = iso.split("-");
  if (p.length !== 3) return null;
  var d = new Date(+p[0], +p[1] - 1, +p[2]);
  if (isNaN(d.getTime())) return null;
  return DAYS[d.getDay()] + " " + (d.getMonth() + 1) + "." + d.getDate() + "." + d.getFullYear();
}

function displayValue(f) {
  var v = val(f.id);
  if (v && f.type === "date") v = formatDate(v) || v;
  return v;
}

/* ---------- build the form from FIELDS ---------- */
function opt(o) { return '<option value="' + esc(o) + '">' + esc(o) + "</option>"; }

function controlHtml(f) {
  var ph = f.placeholder ? ' placeholder="' + esc(f.placeholder) + '"' : "";
  if (f.type === "textarea") return '<textarea id="' + f.id + '" rows="' + (f.rows || 3) + '"' + ph + "></textarea>";
  if (f.type === "select") {
    var first = f.required ? '<option value="">Choose…</option>' : '<option value="">—</option>';
    return '<select id="' + f.id + '">' + first + f.options.map(opt).join("") + "</select>";
  }
  return '<input id="' + f.id + '" type="' + f.type + '" autocomplete="off"' + ph + ">";
}

function labelHtml(f) {
  var tag = f.required ? ' <span class="req">*</span>' : "";
  if (f.hint) tag += ' <span class="opt">(' + esc(f.hint) + ")</span>";
  return '<label for="' + f.id + '">' + esc(f.label) + tag + "</label>";
}

function fieldHtml(f) {
  if (f.type === "checkbox")
    return '<label class="check"><input id="' + f.id + '" type="checkbox"> ' + esc(f.label) + "</label>";
  return labelHtml(f) + controlHtml(f);
}

function renderForm() {
  var html = "", i = 0;
  while (i < FIELDS.length) {
    var f = FIELDS[i], g = FIELDS[i + 1];
    if (f.section) { html += "<h2>" + esc(f.section) + "</h2>"; i += 1; continue; }
    if (f.half && g && g.half) {
      html += '<div class="two"><div>' + fieldHtml(f) + "</div><div>" + fieldHtml(g) + "</div></div>";
      i += 2;
    } else {
      html += fieldHtml(f);
      i += 1;
    }
  }
  $("fields").innerHTML = html;
}

/* ---------- build the email ---------- */
/* Each section becomes a bold heading. A section with one field shows its
 * value right under the heading; a section with several shows bullets.
 * Empty sections are left out. */
function sectionsForEmail() {
  var out = [], cur = null;
  FIELDS.forEach(function (f) {
    if (f.section) { cur = { title: f.section, items: [] }; out.push(cur); return; }
    if (f.inBody === false || !cur) return;
    var v = displayValue(f);
    if (v) cur.items.push({ label: f.label, value: v });
  });
  return out.filter(function (s) { return s.items.length; });
}

function buildEmail() {
  var techName = roleVal("techName");
  var callType = roleVal("callType");
  var jobNo = roleVal("jobNo"), jobName = roleVal("jobName");
  var job = jobNo + (jobName ? " " + jobName : "");

  var html = '<div style="font-family:Aptos,Calibri,sans-serif;font-size:11pt">';
  html += "<p>" + esc(techName.split(" ")[0]) + ",</p>";
  html += "<p>Here is the information for the " + esc(callType.toLowerCase()) + " on " + esc(job) +
          ". Call me if you need anything more specific.</p>";

  sectionsForEmail().forEach(function (s) {
    if (s.items.length === 1 && (s.items[0].label === s.title || s.title === "Customer Contact")) {
      html += '<p style="margin:10pt 0 0"><b>' + esc(s.title) + "</b><br>" + esc(s.items[0].value) + "</p>";
    } else {
      html += '<p style="margin:10pt 0 0"><b>' + esc(s.title) + "</b></p><ul style=\"margin-top:2pt\">";
      s.items.forEach(function (it) {
        html += "<li><b>" + esc(it.label) + (/[?:]$/.test(it.label) ? "" : ":") + "</b> " + esc(it.value) + "</li>";
      });
      html += "</ul>";
    }
  });
  html += "<p>&nbsp;</p></div>";

  return {
    to: [roleVal("techEmail")],
    cc: CC_EMAILS.slice(),
    subject: SUBJECT_LINE + " - " + callType + " - " + job,
    html: html
  };
}

function validate() {
  var missing = [];
  document.querySelectorAll(".invalid").forEach(function (el) { el.classList.remove("invalid"); });
  INPUTS.forEach(function (f) {
    if (f.required && !val(f.id)) { missing.push(f.label); $(f.id).classList.add("invalid"); }
  });
  if (missing.length) return "Please fill in: " + missing.join(", ") + ".";
  var bad = INPUTS.filter(function (f) {
    return f.type === "email" && val(f.id) && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(val(f.id));
  })[0];
  if (bad) { $(bad.id).classList.add("invalid"); return bad.label + " doesn't look right."; }
  return null;
}

/* ---------- Outlook ---------- */
function showMessage(text, kind) {
  var m = $("message");
  m.textContent = text; m.className = kind; m.hidden = !text;
}

function isCompose(item) { return item && item.subject && typeof item.subject.setAsync === "function"; }

function callAsync(fn) {
  return new Promise(function (resolve, reject) {
    fn(function (r) {
      if (!r || r.status === Office.AsyncResultStatus.Succeeded) resolve(r); else reject(r.error);
    });
  });
}

function doneText(base) {
  return roleVal("pcAccess") ? base
    : base + " Reminder: ask your Project Coordinator to give the tech SharePoint / Teams access.";
}


/* ---------- pop-up window mode (opened from the ribbon button) ---------- */
var IN_DIALOG = /[?&]dialog=1/.test(window.location.search);
function qp(name) {
  var m = new RegExp("[?&]" + name + "=([^&]*)").exec(window.location.search);
  return m ? decodeURIComponent(m[1].replace(/\+/g, " ")) : "";
}
function sendToOutlook(email) {
  Office.context.ui.messageParent(JSON.stringify({ action: "create", email: email }));
}
function cancelDialog() {
  if (IN_DIALOG) Office.context.ui.messageParent(JSON.stringify({ action: "cancel" }));
}
function myProfile() {
  if (IN_DIALOG) return { displayName: qp("name"), emailAddress: qp("email") };
  return Office.context.mailbox.userProfile;
}

var remindedPC = false;
function createEmail(e) {
  if (e) e.preventDefault();
  var problem = validate();
  if (problem) { showMessage(problem, "error"); return; }

  var email = buildEmail();
  if (IN_DIALOG) {
    if (!roleVal("pcAccess") && !remindedPC) {
      remindedPC = true;
      showMessage("Reminder: ask your Project Coordinator to give the tech SharePoint / Teams access. Click Create Email again to continue.", "error");
      return;
    }
    sendToOutlook(email);
    return;
  }
  var mailbox = Office.context.mailbox, item = mailbox.item;
  function rec(list) { return list.map(function (a) { return { emailAddress: a, displayName: a }; }); }

  if (isCompose(item)) {
    var jobs = [
      callAsync(function (cb) { item.to.addAsync(rec(email.to), cb); }),
      callAsync(function (cb) { item.subject.setAsync(email.subject, cb); }),
      callAsync(function (cb) { item.body.prependAsync(email.html, { coercionType: Office.CoercionType.Html }, cb); })
    ];
    if (email.cc.length) jobs.push(callAsync(function (cb) { item.cc.addAsync(rec(email.cc), cb); }));
    Promise.all(jobs).then(function () {
      showMessage(doneText("Done. The request is filled in on this email. Check it and click Send."), "ok");
    }).catch(function (err) {
      showMessage("Couldn't fill in this email: " + (err && err.message ? err.message : "unknown error"), "error");
    });
  } else {
    mailbox.displayNewMessageForm({ toRecipients: email.to, ccRecipients: email.cc, subject: email.subject, htmlBody: email.html });
    showMessage(doneText("Done. Your email is open in a new window. Check it and click Send."), "ok");
  }
}

function clearForm() {
  $("form").reset();
  document.querySelectorAll(".invalid").forEach(function (el) { el.classList.remove("invalid"); });
  showMessage("", "");
}

Office.onReady(function () {
  renderForm();
  $("draftNote").hidden = !SHOW_DRAFT_NOTE;
  $("form").addEventListener("submit", createEmail);
  ["input", "change"].forEach(function (ev) {
    $("form").addEventListener(ev, function (e) {
      if (e.target.classList) e.target.classList.remove("invalid");
      if ($("message").className === "error" && !document.querySelector(".invalid")) showMessage("", "");
    });
  });
  $("clearBtn").addEventListener("click", clearForm);
  if (IN_DIALOG) {
    document.body.classList.add("dialog");
    $("cancelBtn").hidden = false;
    $("cancelBtn").addEventListener("click", cancelDialog);
  }
});
