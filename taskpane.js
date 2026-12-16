/*
 * taskpane.js - Log an email to a CASEpeer case, choosing and renaming the
 * documents that go with it.
 *
 * READING an email: pick the case. The pane remembers it and tells you to click
 * Forward; Office.js can't open a forward window itself (only reply, reply-all
 * and a blank new message), and a forward is the only window that carries the
 * original's documents.
 *
 * WRITING an email - usually that forward: the case you just picked is already
 * chosen. Each document gets a checkbox and an editable name. Apply removes the
 * unticked ones, renames by attaching a copy under the new name and then
 * removing the original, checks the email now holds exactly what you chose, and
 * only then adds <caseId>@bcc.casepeer.com to BCC. It can also add
 * [DCL-<caseId>] to the subject so replies can be filed. You press Send.
 *
 * OPTIONAL one-click way: with Microsoft Graph set up in config.js, reading an
 * email offers "Send to CASEpeer", which forwards it through Graph with only
 * the ticked attachments. Off unless config.js is filled in.
 *
 * The case list lives in Office roamingSettings, stored in the user's own
 * mailbox - not on the host serving this page. CASEpeer's API sends
 * Access-Control-Allow-Origin for outlook.casepeer.com only, so it can't be
 * searched from here; the list rides along locally instead.
 */

/* global Office, msal */

(function () {
  "use strict";

  var CFG = window.CASEPEER_CONFIG || {};
  var TAG_PREFIX = CFG.tagPrefix || "DCL";

  var SETTING_KEY = "casepeer.cases.v1";
  var RECENT_KEY = "casepeer.recent.v1";
  var PREFS_KEY = "casepeer.prefs.v1";
  // The case picked on an email, handed to the forward window opened next.
  var PENDING_KEY = "casepeer.pending.v1";
  var PENDING_MAX_AGE = 30 * 60 * 1000;

  var GRAPH = "https://graph.microsoft.com/v1.0";
  // Delegated, so they reach only the signed-in person's own mailbox.
  // Mail.ReadWrite: create the forward and remove unticked attachments.
  // Mail.Send: send it.
  var SCOPES = ["Mail.ReadWrite", "Mail.Send"];

  // displayNewMessageForm throws when its parameters exceed Office's limit.
  // The documented ceiling is 32 KB across all parameters; stay well under it
  // and spend the remainder on the message body. (Fallback path only - the
  // Graph path has no such limit.)
  var BODY_BUDGET = 24000;

  var cases = [];
  var recent = [];
  var prefs = { attachDefault: true, bccOnTag: true };
  var settings = null;
  var chosen = null;        // the case picked in step 1
  var msalApp = null;
  var working = false;
  var docs = [];            // compose: the documents as listed, oldest state
  var docsListed = false;   // compose: whether the list could be read
  var composeType = "";     // compose: "forward", "reply", "newmail" or ""

  // ---------------------------------------------------------------- helpers

  function $(id) { return document.getElementById(id); }

  function esc(s) {
    return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) {
      return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c];
    });
  }

  function status(msg, kind) {
    var el = $("status");
    el.textContent = msg || "";
    el.className = "status" + (kind ? " " + kind : "");
    el.hidden = !msg;
  }

  function errText(e) { return e && e.message ? e.message : String(e); }

  /*
   * Every entry point runs through this. The original add-in swallowed errors
   * in an axios interceptor that returned a resolved empty object, which is
   * why its button appeared to do nothing.
   */
  function guard(label, fn) {
    try {
      fn();
    } catch (e) {
      status(label + ": " + errText(e), "error");
      if (window.console) { console.error(label, e); }
    }
  }

  /*
   * Returns the current item, or null when Office has taken it away. A pinned
   * task pane on new Outlook for Mac nulls mailbox.item (OfficeDev/office-js
   * #6848); the original code dereferenced it regardless and died silently.
   */
  function currentItem() {
    try {
      var mb = Office.context && Office.context.mailbox;
      return (mb && mb.item) || null;
    } catch (e) {
      return null;
    }
  }

  function requireItem() {
    var item = currentItem();
    if (!item) {
      throw new Error(
        "No message is selected. If this task pane is pinned, unpin it and " +
        "select the message again - a pinned pane loses access to the message " +
        "on new Outlook for Mac.");
    }
    return item;
  }

  // In compose mode item.subject is an object with getAsync; in read mode, a string.
  function isCompose(item) {
    return !!(item && item.subject && typeof item.subject.getAsync === "function");
  }

  function officeCall(fn) {
    return new Promise(function (resolve, reject) {
      fn(function (res) {
        if (res.status === Office.AsyncResultStatus.Succeeded) { resolve(res.value); }
        else { reject(new Error(res.error && res.error.message ? res.error.message : "Outlook refused")); }
      });
    });
  }

  function showView(name) {
    $("pick").hidden = name !== "pick";
    $("confirm").hidden = name !== "confirm";
    $("manage").hidden = name !== "manage";
    if (name === "manage") {
      $("count").textContent = String(cases.length);
      $("pref-attach").checked = prefs.attachDefault;
    }
  }

  // ------------------------------------------------------------- case store

  function loadSettings() {
    var raw = settings.get(SETTING_KEY);
    cases = Array.isArray(raw) ? raw : [];
    var r = settings.get(RECENT_KEY);
    recent = Array.isArray(r) ? r : [];
    var p = settings.get(PREFS_KEY);
    if (p && typeof p === "object") {
      if (typeof p.attachDefault === "boolean") { prefs.attachDefault = p.attachDefault; }
      if (typeof p.bccOnTag === "boolean") { prefs.bccOnTag = p.bccOnTag; }
    }
  }

  function saveCases(next, done) {
    settings.set(SETTING_KEY, next);
    settings.saveAsync(function (res) {
      if (res.status === Office.AsyncResultStatus.Succeeded) {
        cases = next;
        done(null);
      } else {
        // Usually the roaming settings size cap (~32 KB per mailbox).
        done(new Error(
          (res.error && res.error.message ? res.error.message : "save failed") +
          " - the case list may be too large. Import fewer cases, or only open ones."));
      }
    });
  }

  // Best effort - a preference that fails to save never blocks filing.
  function savePrefs() {
    settings.set(PREFS_KEY, prefs);
    settings.saveAsync(function () {});
  }

  function noteRecent(id) {
    recent = [id].concat(recent.filter(function (x) { return x !== id; })).slice(0, 5);
    settings.set(RECENT_KEY, recent);
    settings.saveAsync(function () {});
  }

  /* Subject without RE:/FW: prefixes or a case tag, for matching a forward to its original. */
  function normSubject(s) {
    var re = new RegExp("\\[\\s*" + TAG_PREFIX + "[-\\s#]*\\d+\\s*\\]", "gi");
    s = String(s || "").replace(re, " ");
    var prev;
    do {
      prev = s;
      s = s.replace(/^\s*(re|fw|fwd|aw|wg|tr)\s*:\s*/i, "");
    } while (s !== prev);
    return s.replace(/\s+/g, " ").trim().toLowerCase().slice(0, 200);
  }

  /*
   * A fingerprint of the subject, not the subject itself, so nothing about the
   * email is stored - only enough to recognise its forward. (FNV-1a, 32-bit.)
   */
  function subjectKey(subject) {
    var s = normSubject(subject), h = 0x811c9dc5;
    for (var i = 0; i < s.length; i++) {
      h ^= s.charCodeAt(i);
      h = Math.imul ? Math.imul(h, 0x01000193) >>> 0 : (h * 0x01000193) >>> 0;
    }
    return h.toString(16);
  }

  /*
   * Kept in the mailbox (roaming settings) and in this browser, so the forward
   * window - a separate copy of this pane - can pick it up. Only the case id,
   * the time and the subject fingerprint.
   */
  function rememberPending(entry, subject) {
    var p = { id: entry.id, at: Date.now(), s: subjectKey(subject) };
    settings.set(PENDING_KEY, p);
    settings.saveAsync(function () {});
    try { window.localStorage.setItem(PENDING_KEY, JSON.stringify(p)); } catch (e) { /* private mode */ }
  }

  function readPending() {
    var a = settings.get(PENDING_KEY), b = null;
    try { b = JSON.parse(window.localStorage.getItem(PENDING_KEY) || "null"); } catch (e) { b = null; }
    var p = [a, b].filter(function (x) {
      return x && typeof x === "object" && x.id && typeof x.at === "number";
    }).sort(function (x, y) { return y.at - x.at; })[0];
    return p && Date.now() - p.at <= PENDING_MAX_AGE ? p : null;
  }

  function clearPending() {
    try {
      if (settings.get(PENDING_KEY)) {
        settings.remove(PENDING_KEY);
        settings.saveAsync(function () {});
      }
    } catch (e) { /* best effort */ }
    try { window.localStorage.removeItem(PENDING_KEY); } catch (e) { /* private mode */ }
  }

  /*
   * Accepts the CSV that build_roster.py emits, or a JSON array. Only the
   * fields needed to find and address a case are kept, so the stored blob
   * stays inside the roaming settings cap.
   */
  function parseCases(text) {
    text = (text || "").trim();
    if (!text) { throw new Error("Nothing pasted."); }

    var rows;
    if (text.charAt(0) === "[") {
      rows = JSON.parse(text);
    } else {
      var lines = text.split(/\r?\n/).filter(function (l) { return l.trim(); });
      if (!lines.length) { throw new Error("No rows found."); }
      var head = splitCsv(lines[0]).map(function (h) {
        return h.trim().toLowerCase().replace(/[^a-z0-9]/g, "");
      });
      rows = lines.slice(1).map(function (line) {
        var cells = splitCsv(line), obj = {};
        head.forEach(function (h, i) { obj[h] = (cells[i] || "").trim(); });
        return obj;
      });
    }

    var out = [], seen = {};
    rows.forEach(function (r) {
      var id = String(r.caseid || r.case_id || r.id || "").trim();
      var name = String(r.client || r.name || "").trim();
      if (!/^\d{3,12}$/.test(id) || !name || seen[id]) { return; }
      seen[id] = true;
      var entry = { id: id, n: name };
      var court = String(r.courtnumbers || r.court_numbers || r.court || "").trim();
      if (court) { entry.c = court.split(";")[0]; }   // first only, to stay small
      out.push(entry);
    });

    if (!out.length) {
      throw new Error("No usable rows. Each needs a numeric case_id and a client name.");
    }
    return out;
  }

  // Minimal CSV field splitter: handles quoted fields and escaped quotes.
  function splitCsv(line) {
    var out = [], cur = "", q = false;
    for (var i = 0; i < line.length; i++) {
      var ch = line.charAt(i);
      if (q) {
        if (ch === '"') {
          if (line.charAt(i + 1) === '"') { cur += '"'; i++; } else { q = false; }
        } else { cur += ch; }
      } else if (ch === '"') { q = true; }
      else if (ch === ",") { out.push(cur); cur = ""; }
      else { cur += ch; }
    }
    out.push(cur);
    return out;
  }

  // ---------------------------------------------------------------- search

  function score(entry, terms) {
    var hay = (entry.n + " " + (entry.c || "") + " " + entry.id).toLowerCase();
    for (var i = 0; i < terms.length; i++) {
      if (hay.indexOf(terms[i]) === -1) { return -1; }
    }
    return hay.indexOf(terms[0]);   // earlier match ranks higher
  }

  function search(query) {
    var terms = query.toLowerCase().split(/\s+/).filter(Boolean);
    if (!terms.length) {
      var byId = {};
      cases.forEach(function (c) { byId[c.id] = c; });
      return recent.map(function (id) { return byId[id]; }).filter(Boolean);
    }
    return cases
      .map(function (c) { return { c: c, s: score(c, terms) }; })
      .filter(function (x) { return x.s >= 0; })
      .sort(function (a, b) { return a.s - b.s || a.c.n.localeCompare(b.c.n); })
      .slice(0, 50)
      .map(function (x) { return x.c; });
  }

  function renderResults(query) {
    var list = $("results");
    var hits = search(query);

    if (!cases.length) {
      list.innerHTML = '<p class="empty">No cases imported yet. Open <b>Manage cases</b> below.</p>';
      return;
    }
    if (!hits.length) {
      list.innerHTML = '<p class="empty">' +
        (query ? "No case matches " + esc(query) + "." : "Type a client name, case number, or case id.") +
        "</p>";
      return;
    }

    list.innerHTML = hits.map(function (c) {
      return '<div class="case">' +
        '<div class="case-info">' +
          '<div class="case-name">' + esc(c.n) + "</div>" +
          '<div class="case-meta">' + esc(c.c ? c.c + "  ·  " : "") + "#" + esc(c.id) + "</div>" +
        "</div>" +
        '<button class="btn" data-id="' + esc(c.id) + '">Select</button>' +
        "</div>";
    }).join("");

    Array.prototype.forEach.call(list.querySelectorAll("button[data-id]"), function (b) {
      b.addEventListener("click", function () {
        guard("Could not open this case", function () {
          var id = b.getAttribute("data-id");
          choose(cases.filter(function (c) { return c.id === id; })[0]);
        });
      });
    });
  }

  // --------------------------------------------------- step 2: confirm card

  function choose(entry, note) {
    if (!entry) { throw new Error("That case is no longer in the list."); }
    var item = requireItem();
    chosen = entry;
    status("");
    $("c-name").textContent = entry.n;
    $("c-meta").textContent = (entry.c ? entry.c + "  ·  " : "") + "#" + entry.id;
    $("c-note").textContent = note || "";
    $("c-note").hidden = !note;
    $("fallback").hidden = true;
    $("fallback").textContent = "Open a compose window instead";
    $("go").hidden = false;
    $("go").disabled = false;

    var compose = isCompose(item);
    var why = compose ? "" : graphUnavailable(item);
    $("compose-opts").hidden = !compose;
    $("fwd-steps").hidden = compose || !why;
    $("read-opts").hidden = compose || !!why;

    if (compose) {
      chooseCompose(item, entry);
    } else if (why) {
      // The usual way: forward the email and log the forward.
      rememberPending(entry, subjectOf(item));
      $("fwd-case").textContent = entry.n;
      $("go").hidden = true;
      $("fallback").hidden = false;
      $("fallback").textContent = "Or open a compose window with this email attached whole";
      $("go-note").textContent = "";
    } else {
      renderAttachments(item);
      $("go").textContent = "Send to CASEpeer";
      $("go-note").textContent =
        "Sent from your mailbox as a forward to CASEpeer; you'll find it in Sent Items.";
    }
    showView("confirm");
  }

  function subjectOf(item) {
    try { return typeof item.subject === "string" ? item.subject : ""; } catch (e) { return ""; }
  }

  function fmtSize(n) {
    if (typeof n !== "number") { return ""; }
    if (n < 1024) { return n + " B"; }
    if (n < 1048576) { return Math.round(n / 1024) + " KB"; }
    return (n / 1048576).toFixed(1) + " MB";
  }

  function attachmentsOf(item) {
    var list = [];
    try { list = item.attachments || []; } catch (e) { list = []; }
    return list.map(function (a, i) {
      return {
        idx: i,
        name: a.name || "(unnamed)",
        size: a.size,
        kind: String(a.attachmentType || "file").toLowerCase(),   // file | item | cloud
        inline: !!a.isInline
      };
    });
  }

  /*
   * One-click (Graph) way. One checkbox per real attachment, one for all inline
   * pictures (signature logos and the like, off by default), and cloud links
   * listed without a box - they travel as links either way.
   */
  function renderAttachments(item) {
    var atts = attachmentsOf(item);
    var files = atts.filter(function (a) { return !a.inline && a.kind !== "cloud"; });
    var inline = atts.filter(function (a) { return a.inline; });
    var links = atts.filter(function (a) { return !a.inline && a.kind === "cloud"; });
    var html = [];

    files.forEach(function (a) {
      html.push('<label class="att">' +
        '<input type="checkbox" class="att-box" data-idx="' + a.idx + '"' +
        (prefs.attachDefault ? " checked" : "") + " />" +
        '<span class="att-name">' + esc(a.name) + (a.kind === "item" ? " (email)" : "") + "</span>" +
        '<span class="att-size">' + esc(fmtSize(a.size)) + "</span></label>");
    });
    if (inline.length) {
      html.push('<label class="att"><input type="checkbox" id="att-inline" />' +
        '<span class="att-name">' + inline.length + " picture" + (inline.length > 1 ? "s" : "") +
        " inside the message (logos, signatures)</span></label>");
    }
    links.forEach(function (a) {
      html.push('<div class="att disabled"><span class="att-name">' + esc(a.name) +
        "</span><span class=\"att-size\">link</span></div>");
    });

    $("att-list").innerHTML = html.length ? html.join("") : '<p class="empty">No attachments.</p>';
    $("att-bulk").hidden = files.length < 2;

    var note = files.length ? "Ticked files go to the case's Documents." : "";
    if (links.length) { note += (note ? " " : "") + "Shared links go with the email as links."; }
    $("att-note").textContent = note;
  }

  function setAllBoxes(selector, on) {
    Array.prototype.forEach.call(document.querySelectorAll(selector), function (b) { b.checked = on; });
    syncDocRows();
  }

  /* What the person ticked: every attachment, each marked keep or not. */
  function selection(item) {
    var atts = attachmentsOf(item);
    var ticked = {};
    Array.prototype.forEach.call(document.querySelectorAll(".att-box"), function (b) {
      ticked[b.getAttribute("data-idx")] = b.checked;
    });
    var inlineBox = $("att-inline");
    atts.forEach(function (a) {
      if (a.kind === "cloud" && !a.inline) { a.keep = true; }
      else if (a.inline) { a.keep = !!(inlineBox && inlineBox.checked); }
      else { a.keep = !!ticked[String(a.idx)]; }
    });
    return atts;
  }

  // ----------------------------------------------------- Graph (attachments)

  /* Why the one-by-one attachment path can't run here, or "" when it can. */
  function graphUnavailable(item) {
    if (!CFG.clientId || /^ENTRA_/.test(CFG.clientId)) {
      return "the Microsoft Graph setup in config.js isn't finished";
    }
    if (typeof Promise === "undefined" || typeof fetch === "undefined") {
      return "this version of Outlook is too old";
    }
    if (!window.msal || !msal.createNestablePublicClientApplication) {
      return "the Microsoft sign-in library didn't load";
    }
    var req = Office.context.requirements;
    if (!req.isSetSupported("NestedAppAuth", "1.1")) {
      return "this version of Outlook can't sign add-ins in to Microsoft - update Outlook";
    }
    if (!req.isSetSupported("Mailbox", "1.3")) { return "this version of Outlook is too old"; }
    if (item.itemType !== Office.MailboxEnums.ItemType.Message) {
      return "only emails can be forwarded, not calendar items";
    }
    if (!item.itemId) { return "Outlook didn't give the add-in this email's id"; }
    return "";
  }

  function userEmail() {
    try { return Office.context.mailbox.userProfile.emailAddress || ""; } catch (e) { return ""; }
  }

  function getToken() {
    var tenant = CFG.tenantId && !/^ENTRA_/.test(CFG.tenantId) ? CFG.tenantId : "organizations";
    var ready = msalApp ? Promise.resolve(msalApp) :
      msal.createNestablePublicClientApplication({
        auth: { clientId: CFG.clientId, authority: "https://login.microsoftonline.com/" + tenant }
      }).then(function (app) { msalApp = app; return app; });

    return ready.then(function (app) {
      var req = { scopes: SCOPES };
      var hint = userEmail();
      if (hint) { req.loginHint = hint; }
      return app.acquireTokenSilent(req).catch(function (e) {
        // First use, missing consent, or MFA. This runs from a click, so a
        // sign-in popup is allowed.
        var code = String((e && e.errorCode) || "");
        if (e instanceof msal.InteractionRequiredAuthError ||
            /interaction_required|consent_required|login_required/.test(code)) {
          return app.acquireTokenPopup(req);
        }
        throw e;
      });
    }).then(function (r) { return r.accessToken; });
  }

  function graph(token, method, path, body) {
    var opts = { method: method, headers: { Authorization: "Bearer " + token } };
    if (body !== undefined) {
      opts.headers["Content-Type"] = "application/json";
      opts.body = JSON.stringify(body);
    }
    return fetch(GRAPH + path, opts).then(function (res) {
      return res.text().then(function (text) {
        var data = null;
        if (text) { try { data = JSON.parse(text); } catch (e) { data = null; } }
        if (!res.ok) {
          var m = data && data.error && data.error.message ? data.error.message : "HTTP " + res.status;
          var err = new Error(m);
          err.status = res.status;
          throw err;
        }
        return data;
      });
    });
  }

  function enc(id) { return encodeURIComponent(id); }

  /*
   * Pair the forward's attachments with the original's - by name, then by
   * size order among same-named files - and return the ones to remove.
   */
  function removalsFor(draftAtts, sel) {
    var groups = {};
    function group(name) { return groups[name] || (groups[name] = { orig: [], draft: [] }); }
    sel.forEach(function (a) { group(a.name).orig.push(a); });
    draftAtts.forEach(function (d) { group(d.name || "(unnamed)").draft.push(d); });
    var bySize = function (x, y) { return (x.size || 0) - (y.size || 0); };
    var remove = [];
    Object.keys(groups).forEach(function (name) {
      var g = groups[name];
      g.orig.sort(bySize);
      g.draft.sort(bySize);
      g.draft.forEach(function (d, i) {
        if (g.orig[i] && !g.orig[i].keep) { remove.push(d); }
      });
    });
    return remove;
  }

  /* After removals, the forward must carry exactly the ticked files - or nothing is sent. */
  function verifyAttachments(draftAtts, sel) {
    var want = {}, have = {};
    sel.forEach(function (a) { if (a.keep) { want[a.name] = (want[a.name] || 0) + 1; } });
    draftAtts.forEach(function (d) { have[d.name] = (have[d.name] || 0) + 1; });
    sel.forEach(function (a) {
      if ((have[a.name] || 0) !== (want[a.name] || 0)) {
        throw new Error("the forward's attachments didn't match what you ticked (" + a.name + ")");
      }
    });
  }

  function inSequence(tasks) {
    return tasks.reduce(function (p, task) { return p.then(task); }, Promise.resolve());
  }

  function sendViaGraph() {
    var item = requireItem();
    var c = chosen;
    var sel = selection(item);
    var cp = { emailAddress: { address: c.id + "@bcc.casepeer.com", name: "CASEpeer" } };
    var subject = "";
    try { subject = item.subject || ""; } catch (e) { subject = ""; }
    var from = "";
    try {
      if (item.from) { from = item.from.displayName + " <" + item.from.emailAddress + ">"; }
    } catch (e) { from = ""; }
    var restId = Office.context.mailbox.convertToRestId(item.itemId, Office.MailboxEnums.RestVersion.v2_0);

    var token = null, draftId = null, stage = "sign-in";
    busy(true);
    status("Signing in to Microsoft…");

    return getToken().then(function (t) {
      token = t;
      stage = "prepare";
      status("Preparing the forward…");
      // The comment puts the original sender at the top of the note.
      return graph(token, "POST", "/me/messages/" + enc(restId) + "/createForward",
                   { toRecipients: [cp], comment: from ? "From: " + from : "" });
    }).then(function (draft) {
      draftId = draft.id;
      // Keep the original subject (as CASEpeer's own button does) and move the
      // case address to BCC, CASEpeer's convention.
      return graph(token, "PATCH", "/me/messages/" + enc(draftId),
                   { subject: subject, toRecipients: [], bccRecipients: [cp] });
    }).then(function () {
      return graph(token, "GET", "/me/messages/" + enc(draftId) + "/attachments?$select=id,name,size,isInline");
    }).then(function (res) {
      var drop = removalsFor((res && res.value) || [], sel);
      if (drop.length) { status("Leaving out " + drop.length + " unticked attachment(s)…"); }
      return inSequence(drop.map(function (d) {
        return function () {
          return graph(token, "DELETE", "/me/messages/" + enc(draftId) + "/attachments/" + enc(d.id));
        };
      }));
    }).then(function () {
      return graph(token, "GET", "/me/messages/" + enc(draftId) + "/attachments?$select=name");
    }).then(function (res) {
      verifyAttachments((res && res.value) || [], sel);
      stage = "send";
      status("Sending…");
      return graph(token, "POST", "/me/messages/" + enc(draftId) + "/send");
    }).then(function () {
      draftId = null;
      noteRecent(c.id);
      var kept = sel.filter(function (a) { return a.keep && !a.inline && a.kind !== "cloud"; }).length;
      var files = sel.filter(function (a) { return !a.inline && a.kind !== "cloud"; }).length;
      status("Sent to CASEpeer for " + c.n + " (#" + c.id + ")" +
             (files ? " with " + kept + " of " + files + " attachment" + (files > 1 ? "s" : "") : "") +
             ". CASEpeer adds it to the case within about ten minutes.", "ok");
    }).catch(function (err) {
      var cleanup = draftId && token
        ? graph(token, "DELETE", "/me/messages/" + enc(draftId)).catch(function () {})
        : Promise.resolve();
      return cleanup.then(function () {
        status(stage === "send"
          ? "Sending may have failed: " + errText(err) + ". Check Sent Items before trying again."
          : "Not sent - nothing reached CASEpeer. " + errText(err) + ".", "error");
        $("fallback").hidden = stage === "send";
        if (window.console) { console.error("Graph filing failed", err); }
      });
    }).then(function () { busy(false); });
  }

  function busy(on) {
    working = on;
    $("go").disabled = on;
    $("back").disabled = on;
    Array.prototype.forEach.call(document.querySelectorAll("#confirm input"), function (el) {
      el.disabled = on;
    });
    if (!on) { syncDocRows(); }
  }

  // ----------------------------------------------- fallback: compose window

  /*
   * Trim an HTML body to fit Office's parameter budget, cutting at a tag
   * boundary so the truncated markup still renders.
   */
  function fitBody(html) {
    html = html || "";
    if (html.length <= BODY_BUDGET) { return { body: html, truncated: false }; }
    var cut = html.lastIndexOf("<", BODY_BUDGET);
    if (cut < BODY_BUDGET * 0.5) { cut = BODY_BUDGET; }
    return {
      body: html.slice(0, cut) +
        "<hr><p><i>[Truncated by the CASEpeer logger: this message was too " +
        "large for Outlook to hand to a compose window. The full email remains " +
        "in Outlook.]</i></p>",
      truncated: true
    };
  }

  function logEmailCompose(attachOriginal) {
    var item = requireItem();
    var caseId = chosen.id, caseName = chosen.n;
    status("Preparing…");

    var subject = "";
    try { subject = item.subject || ""; } catch (e) { subject = ""; }

    item.body.getAsync(Office.CoercionType.Html, function (result) {
      guard("Could not read the message body", function () {
        if (result.status !== Office.AsyncResultStatus.Succeeded) {
          throw new Error(result.error && result.error.message
            ? result.error.message : "body could not be read");
        }

        var fitted = fitBody(result.value);
        var params = {
          bccRecipients: [caseId + "@bcc.casepeer.com"],
          subject: subject,
          htmlBody: fitted.body
        };

        // The original email itself, so its files at least travel inside it.
        var attached = false;
        try {
          if (attachOriginal && item.itemId) {
            params.attachments = [{
              type: Office.MailboxEnums.AttachmentType.Item,
              itemId: item.itemId,
              name: (subject || "Original message").slice(0, 200) + ".eml"
            }];
            attached = true;
          }
        } catch (e) { attached = false; }

        try {
          Office.context.mailbox.displayNewMessageForm(params);
        } catch (e) {
          // Most likely still over the size limit - retry without the
          // attachment, then without the body, rather than failing outright.
          if (attached) {
            delete params.attachments;
            attached = false;
            try {
              Office.context.mailbox.displayNewMessageForm(params);
            } catch (e2) {
              params.htmlBody = "<p><i>[Body omitted - too large for Outlook to " +
                "pass to a compose window. See the original email in Outlook.]</i></p>";
              Office.context.mailbox.displayNewMessageForm(params);
              fitted.truncated = true;
            }
          } else {
            throw e;
          }
        }

        noteRecent(caseId);
        var notes = [];
        if (fitted.truncated) { notes.push("body truncated to fit"); }
        notes.push(attached ? "original email attached" : "no attachments");
        status("Compose window opened for " + caseName + " (#" + caseId + ") — " +
               notes.join("; ") + ". Send it to file.", "ok");
      });
    });
  }

  // ------------------------------------------------- writing: subject tag

  function tagFor(id) { return "[" + TAG_PREFIX + "-" + id + "]"; }

  /* Replace any existing tag, then append this case's. Subjects cap at 255. */
  function withTag(subject, id) {
    var re = new RegExp("\\s*\\[" + TAG_PREFIX + "[-\\s#]*\\d+\\]", "gi");
    var base = String(subject || "").replace(re, "").replace(/\s+$/, "");
    var tag = tagFor(id);
    var room = 255 - tag.length - 1;
    if (base.length > room) { base = base.slice(0, room); }
    return base ? base + " " + tag : tag;
  }

  // ------------------------------------- writing: documents, BCC, subject

  function chooseCompose(item, entry) {
    $("tag-preview").textContent = tagFor(entry.id);
    $("go").textContent = "Apply";
    $("go").disabled = true;              // until the documents are listed
    $("go-note").textContent = "Nothing reaches CASEpeer until you press Send.";
    $("opt-bcc").checked = true;
    $("opt-tag").checked = false;

    Promise.all([composeKind(item), loadDocs(item)]).then(function (r) {
      if (chosen !== entry) { return; }
      composeType = r[0];
      // A forward is a filing: BCC on, no tag (only CASEpeer sees it). A new
      // email or reply goes to people, so the tag is worth having.
      var fwd = composeType === "forward";
      $("opt-bcc").checked = fwd || prefs.bccOnTag;
      $("opt-tag").checked = !fwd;
      $("go").disabled = false;
    });
  }

  /* "forward", "reply", "newmail" or "" - Mailbox 1.10, else from the subject. */
  function composeKind(item) {
    function fromSubject() {
      return officeCall(function (cb) { item.subject.getAsync(cb); }).then(function (s) {
        return /^\s*(fw|fwd)\s*:/i.test(s || "") ? "forward" : "";
      }).catch(function () { return ""; });
    }
    if (typeof item.getComposeTypeAsync !== "function") { return fromSubject(); }
    return officeCall(function (cb) { item.getComposeTypeAsync(cb); }).then(function (v) {
      return String((v && v.composeType) || "").toLowerCase();
    }).catch(fromSubject);
  }

  function canListDocs() {
    try { return Office.context.requirements.isSetSupported("Mailbox", "1.8"); } catch (e) { return false; }
  }

  function fetchDocs(item) {
    return officeCall(function (cb) { item.getAttachmentsAsync(cb); }).then(function (list) {
      return (list || []).map(function (a) {
        return {
          id: a.id, name: a.name || "(unnamed)", size: a.size,
          kind: String(a.attachmentType || "file").toLowerCase(), inline: !!a.isInline
        };
      });
    });
  }

  function isDoc(a) { return !a.inline && a.kind !== "cloud"; }

  /* "MRI report.pdf" -> base "MRI report", ext ".pdf". The type is never edited. */
  function splitName(name) {
    var m = /^(.+?)(\.[A-Za-z0-9]{1,8})$/.exec(name);
    return m ? { base: m[1], ext: m[2] } : { base: name, ext: "" };
  }

  function loadDocs(item) {
    docs = [];
    docsListed = false;
    $("doc-bulk").hidden = true;
    if (!canListDocs()) {
      $("doc-list").innerHTML = "";
      $("doc-note").textContent = "This version of Outlook can't list the documents here. " +
        "Remove any you don't want with the X in the email.";
      return Promise.resolve();
    }
    $("doc-list").innerHTML = '<p class="empty">Reading the documents…</p>';
    $("doc-note").textContent = "";
    return fetchDocs(item).then(function (list) {
      renderDocs(list, prefs.attachDefault);
    }).catch(function (e) {
      $("doc-list").innerHTML = "";
      $("doc-note").textContent = "Couldn't list the documents (" + errText(e) + "). " +
        "Remove any you don't want with the X in the email.";
    });
  }

  function renderDocs(list, ticked) {
    docs = list.filter(isDoc).map(function (a, k) {
      var parts = a.kind === "file" ? splitName(a.name) : { base: a.name, ext: "" };
      return { k: k, name: a.name, size: a.size, kind: a.kind, base: parts.base, ext: parts.ext };
    });
    docsListed = true;
    var inline = list.filter(function (a) { return a.inline; }).length;
    var links = list.filter(function (a) { return !a.inline && a.kind === "cloud"; });

    var html = docs.map(function (d) {
      var name = d.kind === "file"
        ? '<span class="doc-name-row"><input type="text" class="doc-name" data-k="' + d.k +
          '" value="' + esc(d.base) + '" spellcheck="false" maxlength="240" aria-label="Name for ' +
          esc(d.name) + '" />' + (d.ext ? '<span class="doc-ext">' + esc(d.ext) + "</span>" : "") + "</span>"
        : '<span class="att-name">' + esc(d.name) + " (email)</span>";
      return '<div class="att doc"><input type="checkbox" class="doc-keep" data-k="' + d.k + '"' +
        (ticked ? " checked" : "") + ' aria-label="Keep ' + esc(d.name) + '" />' +
        '<div class="doc-body">' + name + '<span class="att-size">' + esc(fmtSize(d.size)) +
        "</span></div></div>";
    });
    links.forEach(function (a) {
      html.push('<div class="att disabled"><span class="att-name">' + esc(a.name) +
        '</span><span class="att-size">link</span></div>');
    });
    $("doc-list").innerHTML = html.length ? html.join("") : '<p class="empty">No documents attached.</p>';
    $("doc-bulk").hidden = docs.length < 2;

    var notes = [];
    if (docs.length) {
      notes.push("Untick what doesn't belong in the file. To rename, edit the name; the file type stays the same.");
    }
    if (inline) {
      notes.push(inline + " picture" + (inline > 1 ? "s" : "") +
                 " inside the message (logos, signatures) stay as they are.");
    }
    if (links.length) { notes.push("Shared links go as links."); }
    $("doc-note").textContent = notes.join(" ");

    Array.prototype.forEach.call(document.querySelectorAll(".doc-keep"), function (b) {
      b.addEventListener("change", syncDocRows);
    });
    syncDocRows();
  }

  /* A name can't be edited on a document that's being left out. */
  function syncDocRows() {
    Array.prototype.forEach.call(document.querySelectorAll(".doc-keep"), function (b) {
      var input = document.querySelector('.doc-name[data-k="' + b.getAttribute("data-k") + '"]');
      if (input) { input.disabled = working || !b.checked; }
    });
  }

  /* What the person chose for each listed document. */
  function docPlan() {
    return docs.map(function (d) {
      var keepBox = document.querySelector('.doc-keep[data-k="' + d.k + '"]');
      var nameBox = document.querySelector('.doc-name[data-k="' + d.k + '"]');
      var keep = !!(keepBox && keepBox.checked);
      var base = d.base;
      if (keep && nameBox) {
        base = nameBox.value.replace(/\s+/g, " ").trim().replace(/[.\s]+$/, "");
      }
      return { d: d, keep: keep, base: base, finalName: keep ? base + d.ext : d.name };
    });
  }

  function planProblems(plan) {
    var problems = [], finals = {}, originals = {};
    plan.forEach(function (p) {
      if (p.keep) { originals[p.d.name.toLowerCase()] = p; }
    });
    plan.forEach(function (p) {
      if (!p.keep) { return; }
      var label = "“" + p.d.name + "”";
      if (p.finalName !== p.d.name) {
        if (!p.base) { problems.push("Give " + label + " a name."); return; }
        if (/[\\\/:*?"<>|\u0000-\u001f]/.test(p.base)) {
          problems.push("“" + p.base + "” can't contain \\ / : * ? \" < > |"); return;
        }
        if (p.finalName.length > 255) { problems.push("The new name for " + label + " is too long."); return; }
        // Renaming onto another document's current name could swap which file
        // ends up with which name.
        var other = originals[p.finalName.toLowerCase()];
        if (other && other !== p) {
          problems.push("“" + p.finalName + "” is already another document's name. Pick a different one.");
          return;
        }
      }
      var key = p.finalName.toLowerCase();
      if (finals[key]) { problems.push("Two documents would both be called “" + p.finalName + "”."); }
      finals[key] = true;
    });
    // Same name and size: the add-in can't tell them apart, so they must be treated alike.
    var groups = {};
    plan.forEach(function (p) {
      var g = p.d.kind + "|" + p.d.name + "|" + p.d.size;
      (groups[g] = groups[g] || []).push(p);
    });
    Object.keys(groups).forEach(function (g) {
      var ps = groups[g];
      if (ps.length > 1 && ps.some(function (p) {
        return p.keep !== ps[0].keep || p.finalName !== ps[0].finalName;
      })) {
        problems.push("Two documents are both “" + ps[0].d.name + "” and the same size, so the " +
                      "add-in can't tell them apart. Keep or leave out both, or remove one with the X in the email.");
      }
    });
    return problems;
  }

  function docsSignature(list) {
    return list.filter(isDoc).map(function (a) { return a.kind + "|" + a.name + "|" + a.size; })
      .sort().join("\n");
  }

  /*
   * Find a listed document in a fresh list. Attachment ids aren't stable across
   * changes in every Outlook (classic Windows and Mac use positions), so each
   * step re-reads the list and matches by name, kind and size.
   */
  function findDoc(fresh, d) {
    var same = fresh.filter(function (a) { return isDoc(a) && a.kind === d.kind && a.name === d.name; });
    var exact = same.filter(function (a) { return a.size === d.size; });
    if (exact.length) { return exact[0]; }
    return same.length === 1 ? same[0] : null;
  }

  function removeDoc(item, d) {
    return fetchDocs(item).then(function (fresh) {
      var a = findDoc(fresh, d);
      if (!a) { throw new Error("couldn't find “" + d.name + "” in the email"); }
      return officeCall(function (cb) { item.removeAttachmentAsync(a.id, cb); });
    });
  }

  /* Attach a copy under the new name first, so a failure leaves the original in place. */
  function renameDoc(item, p) {
    var label = "“" + p.d.name + "”", copied = false;
    return fetchDocs(item).then(function (fresh) {
      var a = findDoc(fresh, p.d);
      if (!a) { throw new Error("it isn't in the email any more"); }
      return officeCall(function (cb) { item.getAttachmentContentAsync(a.id, cb); });
    }).then(function (content) {
      if (!content || String(content.format).toLowerCase() !== "base64") {
        throw new Error("Outlook can't hand over this kind of attachment");
      }
      return officeCall(function (cb) {
        item.addFileAttachmentFromBase64Async(content.content, p.finalName, { isInline: false }, cb);
      });
    }).then(function () {
      copied = true;
      return removeDoc(item, p.d);
    }).catch(function (e) {
      throw new Error("couldn't rename " + label + " (" + errText(e) + ")" +
        (copied ? ". The email may now hold it under both names"
                : ". It still has its original name"));
    });
  }

  function verifyDocs(fresh, plan) {
    var want = plan.filter(function (p) { return p.keep; })
      .map(function (p) { return p.finalName.toLowerCase(); }).sort();
    var have = fresh.filter(isDoc).map(function (a) { return a.name.toLowerCase(); }).sort();
    if (JSON.stringify(want) === JSON.stringify(have)) { return; }
    var missing = want.filter(function (n) { return have.indexOf(n) < 0; });
    var extra = have.filter(function (n) { return want.indexOf(n) < 0; });
    throw new Error("the email's documents don't match what you chose" +
      (missing.length ? "; missing: " + missing.join(", ") : "") +
      (extra.length ? "; still there: " + extra.join(", ") : ""));
  }

  function setCasepeerBcc(item, caseId) {
    return officeCall(function (cb) { item.bcc.getAsync(cb); }).then(function (bcc) {
      // Swap out any other case's CASEpeer address so one email never files twice.
      var keep = (bcc || []).filter(function (r) {
        return !/@bcc\.casepeer\.com$/i.test(r.emailAddress || "");
      });
      if (caseId) { keep.push({ emailAddress: caseId + "@bcc.casepeer.com", displayName: "CASEpeer" }); }
      return officeCall(function (cb) { item.bcc.setAsync(keep, cb); });
    });
  }

  function applyCompose() {
    var item = requireItem();
    var c = chosen;
    var wantTag = $("opt-tag").checked;
    var wantBcc = $("opt-bcc").checked;
    var plan = docsListed ? docPlan() : [];
    var problems = planProblems(plan);
    if (problems.length) { return status(problems.join(" "), "warn"); }

    var changes = plan.filter(function (p) { return !p.keep || p.finalName !== p.d.name; });
    if (composeType !== "forward") { prefs.bccOnTag = wantBcc; savePrefs(); }
    busy(true);

    var summary = { removed: 0, renamed: 0, kept: plan.filter(function (p) { return p.keep; }).length };
    var steps = Promise.resolve();

    if (docsListed) {
      steps = steps.then(function () { return fetchDocs(item); }).then(function (fresh) {
        if (docsSignature(fresh) !== docsSignature(docs)) {
          renderDocs(fresh, true);
          var e = new Error("The email's documents changed since this list was shown. " +
                            "Check the list, then Apply again.");
          e.stale = true;
          throw e;
        }
        if (!changes.length) { return null; }
        status("Updating documents…");
        // CASEpeer comes off BCC while documents change, so a half-finished
        // email can't be filed by pressing Send.
        return setCasepeerBcc(item, null).then(function () {
          var tasks = [];
          plan.forEach(function (p) {
            if (!p.keep) {
              tasks.push(function () { return removeDoc(item, p.d).then(function () { summary.removed++; }); });
            }
          });
          plan.forEach(function (p) {
            if (p.keep && p.finalName !== p.d.name) {
              tasks.push(function () { return renameDoc(item, p).then(function () { summary.renamed++; }); });
            }
          });
          return inSequence(tasks);
        }).then(function () {
          return fetchDocs(item);
        }).then(function (after) {
          verifyDocs(after, plan);
        });
      });
    }
    if (wantTag) {
      steps = steps.then(function () {
        return officeCall(function (cb) { item.subject.getAsync(cb); });
      }).then(function (subject) {
        return officeCall(function (cb) { item.subject.setAsync(withTag(subject, c.id), cb); });
      });
    }
    // The box is the truth: ticked adds this case's address, unticked removes any.
    steps = steps.then(function () { return setCasepeerBcc(item, wantBcc ? c.id : null); });

    steps.then(function () {
      noteRecent(c.id);
      clearPending();
      var parts = [];
      if (docsListed && plan.length) {
        parts.push(summary.kept + " document" + (summary.kept === 1 ? "" : "s") +
          (summary.renamed ? ", " + summary.renamed + " renamed" : "") +
          (summary.removed ? ", " + summary.removed + " left out" : ""));
      }
      if (wantTag) { parts.push("subject tagged " + tagFor(c.id)); }
      parts.push(wantBcc ? "CASEpeer in BCC" : "not copied to CASEpeer, so it won't be filed");
      status("Ready for " + c.n + " (#" + c.id + "): " + parts.join("; ") +
             ". Check the email, then press Send.", "ok");
      if (docsListed) { return fetchDocs(item).then(function (l) { renderDocs(l, true); }); }
    }).catch(function (err) {
      if (err.stale) { return status(err.message, "warn"); }
      status("Stopped: " + errText(err) + ". CASEpeer is not in BCC, so nothing will be filed " +
             "if you send now. Check the email's documents, then Apply again.", "error");
      if (window.console) { console.error("Apply failed", err); }
      if (docsListed) {
        return fetchDocs(item).then(function (l) { renderDocs(l, true); }).catch(function () {});
      }
    }).then(function () { busy(false); });
  }

  // --------------------------------------------------------------- wiring

  function go() {
    if (working) { return; }
    var item = requireItem();
    if (isCompose(item)) { return applyCompose(); }
    if (graphUnavailable(item)) { return logEmailCompose(true); }
    sendViaGraph();
  }

  function wire() {
    $("q").addEventListener("input", function () {
      guard("Search failed", function () { renderResults($("q").value); });
    });
    $("go").addEventListener("click", function () { guard("Could not finish", go); });
    $("back").addEventListener("click", function () {
      if (working) { return; }
      status("");
      showView("pick");
    });
    $("fallback").addEventListener("click", function () {
      guard("Could not open a compose window", function () {
        $("fallback").hidden = true;
        logEmailCompose(true);
      });
    });
    $("att-all").addEventListener("click", function () { setAllBoxes(".att-box", true); });
    $("att-none").addEventListener("click", function () { setAllBoxes(".att-box", false); });
    $("doc-all").addEventListener("click", function () { setAllBoxes(".doc-keep", true); });
    $("doc-none").addEventListener("click", function () { setAllBoxes(".doc-keep", false); });

    $("open-manage").addEventListener("click", function () { showView("manage"); });
    $("close-manage").addEventListener("click", function () {
      showView("pick");
      renderResults($("q").value);
    });
    $("pref-attach").addEventListener("change", function () {
      prefs.attachDefault = $("pref-attach").checked;
      savePrefs();
    });

    $("import").addEventListener("click", function () {
      guard("Import failed", function () {
        var parsed = parseCases($("paste").value);
        saveCases(parsed, function (err) {
          if (err) { return status(err.message, "error"); }
          $("paste").value = "";
          $("count").textContent = String(cases.length);
          status("Imported " + cases.length + " case(s).", "ok");
          showView("pick");
          renderResults($("q").value);
        });
      });
    });

    $("clear").addEventListener("click", function () {
      guard("Clear failed", function () {
        saveCases([], function (err) {
          if (err) { return status(err.message, "error"); }
          recent = [];
          $("count").textContent = "0";
          status("Case list cleared.", "ok");
          renderResults("");
        });
      });
    });

    // A pane that stays open while another email is selected starts over.
    try {
      Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, function () {
        if (working) { return; }
        guard("Could not reload", start);
      });
    } catch (e) { /* Mailbox 1.5+ only; older clients reopen the pane instead */ }
  }

  /*
   * In a forward of the email a case was just picked on, pick it again - the
   * person still sees the case and confirms it with Apply.
   */
  function pickUpPending(item) {
    var p = readPending();
    if (!p) { return; }
    officeCall(function (cb) { item.subject.getAsync(cb); }).then(function (subject) {
      if (subjectKey(subject) !== p.s || chosen || currentItem() !== item) { return; }
      var entry = cases.filter(function (c) { return c.id === p.id; })[0];
      if (!entry) { return; }
      guard("Could not open this case", function () {
        choose(entry, "Picked on the email you just opened. Wrong case? Click Back.");
      });
    }).catch(function () { /* leave the search open */ });
  }

  function start() {
    chosen = null;
    docs = [];
    docsListed = false;
    composeType = "";
    status("");
    showView("pick");
    renderResults($("q").value);
    var item = currentItem();
    if (!item) {
      return status("No message selected. If this pane is pinned, unpin it and " +
                    "select a message.", "warn");
    }
    if (isCompose(item)) { pickUpPending(item); }
  }

  Office.onReady(function () {
    guard("Startup failed", function () {
      settings = Office.context.roamingSettings;
      loadSettings();
      wire();
      start();
    });
  });
})();
