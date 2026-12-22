/* Inbox Desk: an Outlook pane that sorts the inbox into five tiers and files
   each email with one click. Every change to the mailbox happens only when a
   button is clicked. Nothing is ever sent or deleted by this code. */
(function () {
  "use strict";
  var R = Rules, TIERS = R.TIERS;
  var TIER_NAMES = {}; TIERS.forEach(function (t) { TIER_NAMES[t.name] = t.n; });
  var GRAPH = "https://graph.microsoft.com/v1.0";
  var SCOPES = ["Mail.ReadWrite", "User.Read"];
  var SELECT = "id,subject,from,toRecipients,ccRecipients,receivedDateTime,bodyPreview,conversationId,categories,importance,inferenceClassification,parentFolderId";
  var HIDE = { "conversation history": 1, "outbox": 1, "sync issues": 1, "rss feeds": 1, "clutter": 1, "junk email": 1 };
  var KEY = "inboxDesk", MANUAL_KEY = "inboxDesk.manual", MAX_MSGS = 500;

  var S = {
    demo: false, settings: null, tab: "inbox", msgs: [], folders: [], folderById: {}, well: {},
    current: null, pca: null, collapsed: { 5: true }, confirmTag: false, manual: {}, capped: false
  };

  // ---------- tiny DOM helpers (email text is always set as text, never HTML) ----------
  function $(s) { return document.querySelector(s); }
  function h(tag, props) {
    var e = document.createElement(tag), k;
    for (k in (props || {})) {
      var v = props[k];
      if (v === false || v == null) continue;
      if (k === "class") e.className = v;
      else if (k === "text") e.textContent = v;
      else if (k.slice(0, 2) === "on") e.addEventListener(k.slice(2), v);
      else e.setAttribute(k, v === true ? "" : v);
    }
    for (var i = 2; i < arguments.length; i++) {
      [].concat(arguments[i]).forEach(function (c) {
        if (c == null || c === false) return;
        e.appendChild(c.nodeType ? c : document.createTextNode(String(c)));
      });
    }
    return e;
  }
  function btn(label, onclick, cls, title) {
    return h("button", { class: "btn" + (cls ? " " + cls : ""), type: "button", onclick: onclick, title: title }, label);
  }
  function sleep(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }
  function firstName(name) { return String(name || "").trim().split(/\s+/)[0] || ""; }

  var toastTimer;
  function toast(text, action, bad) {
    var t = $("#toast"); t.textContent = ""; t.className = bad ? "bad" : "";
    t.appendChild(h("span", { text: text }));
    if (action) t.appendChild(h("button", { type: "button", onclick: function () { t.hidden = true; action.fn(); } }, action.label));
    t.hidden = false; clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { t.hidden = true; }, bad ? 12000 : 8000);
  }
  function showError(e) { toast((e && e.message) || String(e), null, true); }
  function setBusy(text) { var b = $("#busy"); b.hidden = !text; b.textContent = text || ""; }

  // ---------- settings ----------
  function loadSettings() {
    var raw = null;
    try { raw = Office.context.roamingSettings.get(KEY); } catch (e) { /* not in Outlook */ }
    if (!raw) { try { raw = JSON.parse(localStorage.getItem(KEY) || "null"); } catch (e) { raw = null; } }
    S.settings = R.mergeSettings(raw || {});
    try { S.manual = JSON.parse(localStorage.getItem(MANUAL_KEY) || "{}") || {}; } catch (e) { S.manual = {}; }
  }
  function saveSettings() {
    if (S.demo) return;
    try { localStorage.setItem(KEY, JSON.stringify(S.settings)); } catch (e) { /* ignore */ }
    try { Office.context.roamingSettings.set(KEY, S.settings); Office.context.roamingSettings.saveAsync(); } catch (e) { /* ignore */ }
  }
  function saveManual() {
    if (S.demo) return;
    var keep = {}; S.msgs.forEach(function (m) { if (S.manual[m.id]) keep[m.id] = S.manual[m.id]; });
    S.manual = keep;
    try { localStorage.setItem(MANUAL_KEY, JSON.stringify(keep)); } catch (e) { /* ignore */ }
  }
  function needsSetup() { return !S.demo && !S.settings.clientId; }

  // ---------- Microsoft sign-in and mailbox calls ----------
  function getToken() {
    if (!S.pca) {
      S.pca = msal.createNestablePublicClientApplication({
        auth: { clientId: S.settings.clientId, authority: "https://login.microsoftonline.com/" + (S.settings.tenantId || "common") }
      });
    }
    return S.pca.then(function (pca) {
      var req = { scopes: SCOPES };
      return pca.acquireTokenSilent(req).catch(function () { return pca.acquireTokenPopup(req); });
    }).then(function (r) { return r.accessToken; });
  }

  async function graph(path, opts) {
    opts = opts || {};
    if (S.demo) return Demo.handle(path, opts);
    var token = await getToken();
    var url = path.indexOf("http") === 0 ? path : GRAPH + path;
    for (var attempt = 0; attempt < 4; attempt++) {
      var r = await fetch(url, {
        method: opts.method || "GET",
        headers: { Authorization: "Bearer " + token, "Content-Type": "application/json" },
        body: opts.body ? JSON.stringify(opts.body) : undefined
      });
      if (r.status === 429 || r.status === 503) { await sleep((Number(r.headers.get("Retry-After")) || 2) * 1000); continue; }
      if (r.status === 204) return null;
      var j = await r.json().catch(function () { return null; });
      if (!r.ok) throw new Error((j && j.error && j.error.message) || ("Microsoft returned an error (" + r.status + ")."));
      return j;
    }
    throw new Error("Microsoft is busy. Try again in a minute.");
  }

  async function batch(reqs) {
    var out = {};
    for (var i = 0; i < reqs.length; i += 20) {
      var chunk = reqs.slice(i, i + 20).map(function (r) {
        return r.body ? Object.assign({ headers: { "Content-Type": "application/json" } }, r) : r;
      });
      var res = await graph("/$batch", { method: "POST", body: { requests: chunk } });
      (res.responses || []).forEach(function (x) { out[x.id] = x; });
    }
    return out;
  }

  // ---------- loading ----------
  function norm(m) {
    function ea(x) {
      return x && x.emailAddress ? { name: x.emailAddress.name || "", address: (x.emailAddress.address || "").toLowerCase() } : { name: "", address: "" };
    }
    return {
      id: m.id, subject: m.subject || "(no subject)", from: ea(m.from), to: (m.toRecipients || []).map(ea),
      cc: (m.ccRecipients || []).map(ea), received: m.receivedDateTime, preview: m.bodyPreview || "",
      importance: m.importance || "normal", focused: m.inferenceClassification !== "other",
      categories: m.categories || [], conversationId: m.conversationId, parentFolderId: m.parentFolderId, hist: {}
    };
  }
  function compute(m) {
    m.c = R.classify(m, S.settings, new Date());
    if (S.manual[m.id]) { m.c.tier = S.manual[m.id]; m.c.reasons = ["You set this tier"]; }
    m.sug = R.suggestFolders(m, S.folders, S.settings, m.hist);
  }
  function sortMsgs() {
    S.msgs.sort(function (a, b) { return a.c.tier - b.c.tier || new Date(a.received) - new Date(b.received); });
  }

  async function loadFolders() {
    var names = ["inbox", "sentitems", "drafts", "deleteditems", "junkemail", "archive", "outbox"];
    var res = await batch(names.map(function (w) { return { id: w, method: "GET", url: "/me/mailFolders/" + w + "?$select=id" }; }));
    S.well = {};
    names.forEach(function (w) { if (res[w] && res[w].status === 200) S.well[w] = res[w].body.id; });
    var sys = {}; Object.keys(S.well).forEach(function (w) { sys[S.well[w]] = true; });
    var all = [], fields = "?$top=100&$select=id,displayName,childFolderCount";
    var queue = [{ url: "/me/mailFolders" + fields, path: "" }];
    while (queue.length) {
      var q = queue.shift(), url = q.url;
      while (url) {
        var r = await graph(url);
        (r.value || []).forEach(function (f) {
          var path = q.path ? q.path + " / " + f.displayName : f.displayName;
          if (!sys[f.id] && !HIDE[String(f.displayName).toLowerCase()]) all.push({ id: f.id, name: f.displayName, path: path });
          if (f.childFolderCount > 0 && f.id !== S.well.deleteditems && f.id !== S.well.junkemail) {
            queue.push({ url: "/me/mailFolders/" + f.id + "/childFolders" + fields, path: f.id === S.well.inbox ? "" : path });
          }
        });
        url = r["@odata.nextLink"] || null;
      }
    }
    all.sort(function (a, b) { return a.path.localeCompare(b.path, undefined, { sensitivity: "base" }); });
    S.folders = all; S.folderById = {};
    all.forEach(function (f) { S.folderById[f.id] = f; });
  }

  async function loadInbox() {
    var url = "/me/mailFolders/inbox/messages?$top=100&$select=" + SELECT + "&$orderby=receivedDateTime desc", list = [];
    S.capped = false;
    while (url) {
      var r = await graph(url);
      list = list.concat((r.value || []).map(norm));
      url = r["@odata.nextLink"] || null;
      if (list.length >= MAX_MSGS && url) { S.capped = true; break; }
    }
    S.msgs = list; S.msgs.forEach(compute); sortMsgs(); saveManual();
  }

  function threadUrl(cid) {
    return "/me/messages?$filter=" + encodeURIComponent("conversationId eq '" + String(cid).replace(/'/g, "''") + "'") + "&$select=id,parentFolderId&$top=30";
  }
  function foldersFrom(values) {
    var ids = [];
    (values || []).forEach(function (v) { if (S.folderById[v.parentFolderId] && ids.indexOf(v.parentFolderId) < 0) ids.push(v.parentFolderId); });
    return ids;
  }
  // Looks up where the rest of each thread was filed. Runs after the list is on screen.
  async function loadThreadHistory() {
    var need = S.msgs.filter(function (m) { return m.conversationId && !m.hist.thread; });
    if (!need.length) return;
    try {
      var res = await batch(need.map(function (m, i) { return { id: "t" + i, method: "GET", url: threadUrl(m.conversationId) }; }));
      need.forEach(function (m, i) {
        var x = res["t" + i];
        m.hist.thread = x && x.status === 200 ? foldersFrom(x.body.value) : [];
        compute(m);
      });
      sortMsgs(); render();
    } catch (e) { /* the list still works without thread history */ }
  }
  async function loadHistoryFor(m) {
    if (m.conversationId && !m.hist.thread) {
      try { m.hist.thread = foldersFrom((await graph(threadUrl(m.conversationId))).value); } catch (e) { m.hist.thread = []; }
    }
    var internal = S.settings.myDomain && m.from.address.split("@")[1] === S.settings.myDomain.toLowerCase();
    if (!m.hist.sender && m.from.address && !internal) {
      try {
        var r = await graph("/me/messages?$search=" + encodeURIComponent('"from:' + m.from.address + '"') + "&$select=id,parentFolderId&$top=50");
        var counts = {};
        (r.value || []).forEach(function (v) { if (S.folderById[v.parentFolderId]) counts[v.parentFolderId] = (counts[v.parentFolderId] || 0) + 1; });
        m.hist.sender = counts;
      } catch (e) { m.hist.sender = {}; }
    }
  }

  async function loadAll() {
    if (needsSetup()) return render();
    setBusy("Reading your inbox\u2026");
    try {
      await loadFolders();
      await loadInbox();
      render();
      loadThreadHistory();
    } catch (e) { showError(e); } finally { setBusy(null); }
  }

  function currentRestId() {
    try {
      var it = Office.context.mailbox.item;
      if (!it || !it.itemId) return null;
      return Office.context.mailbox.convertToRestId(it.itemId, Office.MailboxEnums.RestVersion.v2_0);
    } catch (e) { return null; }
  }
  async function loadCurrent() {
    if (needsSetup()) return render();
    var id = S.demo ? Demo.firstId() : currentRestId();
    if (!id) { S.current = null; return render(); }
    try {
      if (!S.folders.length) await loadFolders();
      var m = S.msgs.filter(function (x) { return x.id === id; })[0];
      if (!m) m = norm(await graph("/me/messages/" + id + "?$select=" + SELECT));
      S.current = m; compute(m); render();
      await loadHistoryFor(m);
      if (S.current === m) { compute(m); render(); }
    } catch (e) { showError(e); }
  }

  // ---------- actions (each one runs only from a button click) ----------
  function removeMsg(m) {
    S.msgs = S.msgs.filter(function (x) { return x !== m; });
    if (S.current === m) S.current = { filed: true };
  }
  async function fileTo(m, folder) {
    try {
      var r = await graph("/me/messages/" + m.id + "/move", { method: "POST", body: { destinationId: folder.id } });
      removeMsg(m); closePicker(); render();
      toast("Filed to " + folder.name + ".", { label: "Undo", fn: function () { undoMove(r.id, m); } });
    } catch (e) { showError(e); }
  }
  async function undoMove(newId, m) {
    try {
      var r = await graph("/me/messages/" + newId + "/move", { method: "POST", body: { destinationId: "inbox" } });
      m.id = r.id; S.msgs.push(m); sortMsgs();
      if (S.current && S.current.filed) S.current = m;
      render(); toast("Moved back to the inbox.");
    } catch (e) { showError(e); }
  }
  async function newFolderAndFile(name, m) {
    try {
      var f = await graph("/me/mailFolders/inbox/childFolders", { method: "POST", body: { displayName: name } });
      var folder = { id: f.id, name: f.displayName, path: f.displayName };
      S.folders.push(folder); S.folderById[folder.id] = folder;
      await fileTo(m, folder);
    } catch (e) { showError(e); }
  }

  function tierCat(m) { return m.categories.filter(function (c) { return TIER_NAMES[c]; })[0] || null; }
  function catsWithTier(m) {
    return m.categories.filter(function (c) { return !TIER_NAMES[c]; }).concat(TIERS[m.c.tier - 1].name);
  }
  function pendingTags() { return S.msgs.filter(function (m) { return tierCat(m) !== TIERS[m.c.tier - 1].name; }); }

  // Makes sure the five tier categories exist in Outlook, each with its color.
  function ensureCategories() {
    return new Promise(function (resolve) {
      try {
        var mc = Office.context.mailbox.masterCategories;
        mc.getAsync(function (r) {
          var have = {}; (r.value || []).forEach(function (c) { have[c.displayName] = true; });
          var add = TIERS.filter(function (t) { return !have[t.name]; }).map(function (t) {
            return { displayName: t.name, color: Office.MailboxEnums.CategoryColor[t.color] };
          });
          if (!add.length) return resolve();
          mc.addAsync(add, function () { resolve(); });
        });
      } catch (e) { resolve(); }
    });
  }
  async function tagAll() {
    var list = pendingTags(); S.confirmTag = false;
    if (!list.length) return render();
    setBusy("Tagging " + list.length + " emails\u2026");
    try {
      if (!S.demo) await ensureCategories();
      var res = await batch(list.map(function (m, i) {
        return { id: "p" + i, method: "PATCH", url: "/me/messages/" + m.id, body: { categories: catsWithTier(m) } };
      }));
      var done = 0;
      list.forEach(function (m, i) { var x = res["p" + i]; if (x && x.status < 300) { m.categories = catsWithTier(m); done++; } });
      toast(done === list.length ? "Tagged " + done + " emails." : "Tagged " + done + " of " + list.length + ". Try again for the rest.", null, done !== list.length);
    } catch (e) { showError(e); } finally { setBusy(null); render(); }
  }
  async function setTier(m, n) {
    S.manual[m.id] = n; saveManual(); compute(m); sortMsgs(); render();
    try {
      if (!S.demo) await ensureCategories();
      await graph("/me/messages/" + m.id, { method: "PATCH", body: { categories: catsWithTier(m) } });
      m.categories = catsWithTier(m);
    } catch (e) { return showError(e); }
    var addr = m.from.address;
    toast("Moved to " + TIERS[n - 1].title + ".", addr ? { label: "Always for this sender", fn: function () {
      S.settings.senderTiers[addr] = n; saveSettings(); S.msgs.forEach(compute); sortMsgs(); render();
      toast("Saved. Mail from " + addr + " goes to " + TIERS[n - 1].title + ".");
    } } : null);
  }
  async function handOff(m, person, what) {
    if (!person.email) return toast("Add an email address for " + person.name + " in Settings first.", null, true);
    try {
      await graph("/me/messages/" + m.id + "/createForward", { method: "POST", body: {
        comment: firstName(person.name) + ",\n\nCan you please handle " + what + " on this? Thanks.",
        toRecipients: [{ emailAddress: { address: person.email, name: person.name } }]
      } });
      toast("A forward to " + firstName(person.name) + " is in Drafts. Review it and send.");
    } catch (e) { showError(e); }
  }
  function openInOutlook(m) {
    try {
      Office.context.mailbox.displayMessageForm(Office.context.mailbox.convertToEwsId(m.id, Office.MailboxEnums.RestVersion.v2_0));
    } catch (e) { showError(e); }
  }
  function replyHere() {
    try { Office.context.mailbox.item.displayReplyForm(""); } catch (e) { showError(e); }
  }

  // ---------- folder picker ----------
  function closePicker() { var p = $("#picker"); p.hidden = true; p.textContent = ""; }
  function openPicker(m) {
    var p = $("#picker"); p.textContent = "";
    var list = h("div", { class: "list" });
    var input = h("input", { type: "text", placeholder: "Type a folder name", "aria-label": "Find a folder" });
    function draw() {
      var q = input.value.trim().toLowerCase(); list.textContent = "";
      var hits = S.folders.filter(function (f) { return !q || f.path.toLowerCase().indexOf(q) >= 0; });
      hits.slice(0, 60).forEach(function (f) { list.appendChild(btn(f.path, function () { fileTo(m, f); })); });
      if (hits.length > 60) list.appendChild(h("p", { class: "why", text: "Keep typing to narrow the list." }));
      var exact = S.folders.some(function (f) { return f.name.toLowerCase() === q; });
      if (q && !exact) {
        var name = input.value.trim();
        list.appendChild(btn("Create \u201c" + name + "\u201d under Inbox and file there", function () { newFolderAndFile(name, m); }, "check"));
      }
    }
    input.addEventListener("input", draw);
    p.appendChild(h("div", { class: "toolbar" }, btn("Cancel", closePicker), h("strong", { text: "File to which folder?" })));
    p.appendChild(input); p.appendChild(list);
    p.hidden = false; draw(); input.focus();
  }

  // ---------- rendering ----------
  function ageText(iso) {
    var ms = Date.now() - new Date(iso).getTime(), hrs = Math.floor(ms / 3600e3);
    if (hrs < 1) return "just now";
    if (hrs < 24) return hrs + "h ago";
    return Math.floor(hrs / 24) + "d ago";
  }
  function card(m, full) {
    var c = h("div", { class: "card" });
    c.style.setProperty("--tc", "var(--t" + m.c.tier + ")");
    c.appendChild(h("div", { class: "who" }, h("span", { text: m.from.name || m.from.address || "(unknown sender)" }), h("span", { text: ageText(m.received) })));
    c.appendChild(h("div", { class: "subject", text: m.subject }));
    if (m.preview) c.appendChild(h("div", { class: "preview", text: m.preview }));
    c.appendChild(h("div", { class: "chips" }, m.c.reasons.map(function (r) {
      return h("span", { class: "chip" + (/^Waiting/.test(r) ? " aged" : ""), text: r });
    })));

    var acts = h("div", { class: "actions" });
    var strong = m.sug.filter(function (s) { return s.strength === "strong"; });
    m.sug.slice(0, full ? 4 : 3).forEach(function (s) {
      var only = s.strength === "strong" && strong.length === 1;
      acts.appendChild(btn(s.strength === "strong" ? "File to " + s.folder.name : s.folder.name + "?",
        function () { fileTo(m, s.folder); }, only ? "primary" : (s.strength === "strong" ? "" : "check"), s.why));
    });
    acts.appendChild(btn("Other folder\u2026", function () { openPicker(m); }));
    var follow = S.settings.followUpFolder && S.folders.filter(function (f) { return f.name.toLowerCase() === S.settings.followUpFolder.toLowerCase(); })[0];
    if (follow) acts.appendChild(btn("Waiting on someone", function () { fileTo(m, follow); }, "", "File to " + follow.name));
    if (m.c.handoff) m.c.handoff.people.forEach(function (p) {
      acts.appendChild(btn("Hand off to " + firstName(p.name), function () { handOff(m, p, m.c.handoff.what); }, "", "Drafts a forward. Nothing is sent."));
    });
    if (full && !S.demo) acts.appendChild(btn("Reply", replyHere));
    if (!full && !S.demo) acts.appendChild(btn("Open", function () { openInOutlook(m); }, "link"));
    c.appendChild(acts);
    if (full) m.sug.forEach(function (s) { c.appendChild(h("div", { class: "why", text: s.folder.name + ": " + s.why })); });
    if (full && strong.length > 1) c.appendChild(h("div", { class: "why", text: "More than one folder fits. Pick one." }));

    var dots = h("div", { class: "tierdots" }, "Tier");
    TIERS.forEach(function (t) {
      dots.appendChild(h("button", { type: "button", "aria-pressed": String(t.n === m.c.tier), title: t.title, "aria-label": "Tier " + t.n + ", " + t.title,
        onclick: function () { if (t.n !== m.c.tier) setTier(m, t.n); } }, String(t.n)));
    });
    c.appendChild(dots);
    return c;
  }

  function setupNotice() {
    return h("div", { class: "empty" },
      h("p", { text: "One step left: add the application ID from your setup guide." }),
      btn("Open Settings", function () { setTab("settings"); }, "primary"));
  }

  function renderInbox(v) {
    if (needsSetup()) return v.appendChild(setupNotice());
    var counts = [0, 0, 0, 0, 0]; S.msgs.forEach(function (m) { counts[m.c.tier - 1]++; });
    var pending = pendingTags().length;
    var tagBtn = btn(pending ? "Tag " + pending + " in Outlook" : "Tags are up to date", function () { S.confirmTag = true; render(); });
    tagBtn.disabled = !pending;
    v.appendChild(h("div", { class: "toolbar" }, btn("Refresh", loadAll), tagBtn));
    v.appendChild(h("p", { class: "summary", text: S.msgs.length + " open. " + counts[0] + " today. " + counts[1] + " need you. " + counts[2] + " quick. " + counts[3] + " to hand off." }));
    if (S.capped) v.appendChild(h("p", { class: "summary", text: "Showing the newest " + MAX_MSGS + " emails. Older ones are not listed." }));
    if (S.confirmTag) {
      v.appendChild(h("div", { class: "confirm" },
        h("div", { text: "Tag " + pending + " emails with their tier? This adds a color category to each one. Nothing is moved." }),
        h("div", { class: "row" }, btn("Tag them", tagAll, "primary"), btn("Cancel", function () { S.confirmTag = false; render(); }))));
    }
    if (!S.msgs.length) return v.appendChild(h("p", { class: "empty", text: "Your inbox is clear." }));

    TIERS.forEach(function (t) {
      var list = S.msgs.filter(function (m) { return m.c.tier === t.n; });
      if (!list.length) return;
      var open = !S.collapsed[t.n];
      var sec = h("section", { class: "tier", "data-n": t.n });
      sec.appendChild(h("button", { class: "head", type: "button", "aria-expanded": String(open),
        onclick: function () { S.collapsed[t.n] = open; render(); } },
        h("span", { text: t.n + ". " + t.title }), h("span", { text: list.length + (open ? " \u25be" : " \u25b8") })));
      if (open) {
        var groups = {}, order = [];
        list.forEach(function (m) {
          var s = m.sug.filter(function (x) { return x.strength === "strong"; });
          var key = s.length === 1 ? s[0].folder.name : "No folder match yet";
          if (!groups[key]) { groups[key] = []; order.push(key); }
          groups[key].push(m);
        });
        order.sort(function (a, b) { return (a === "No folder match yet") - (b === "No folder match yet"); });
        order.forEach(function (key) {
          sec.appendChild(h("div", { class: "matter", text: key }));
          groups[key].forEach(function (m) { sec.appendChild(card(m, false)); });
        });
      }
      v.appendChild(sec);
    });
  }

  function renderEmail(v) {
    if (needsSetup()) return v.appendChild(setupNotice());
    if (!S.current) return v.appendChild(h("p", { class: "empty", text: "Select an email in Outlook to see where it goes." }));
    if (S.current.filed) return v.appendChild(h("p", { class: "empty", text: "Filed. Select the next email." }));
    v.appendChild(card(S.current, true));
  }

  function renderSettings(v) {
    var s = S.settings, f = h("div", { class: "form" });
    function field(label, value, hint) {
      var input = h("input", { type: "text", value: value || "" });
      f.appendChild(h("label", null, label, hint ? h("p", { class: "hint", text: hint }) : null, input));
      return input;
    }
    function person(label, p) {
      var n = h("input", { type: "text", value: p.name || "", placeholder: "Name", "aria-label": label + " name" });
      var e = h("input", { type: "text", value: p.email || "", placeholder: "Email", "aria-label": label + " email" });
      f.appendChild(h("label", null, label, h("div", { class: "pair" }, n, e)));
      return function () { return { name: n.value.trim(), email: e.value.trim() }; };
    }
    if (S.demo) f.appendChild(h("p", { class: "hint", text: "Demo mode. Changes here are not saved." }));
    var clientId = field("Application (client) ID", s.clientId, "From the app registration in your setup guide.");
    var tenantId = field("Directory (tenant) ID", s.tenantId, "Also from the app registration.");
    f.appendChild(h("h2", { text: "Who gets what" }));
    var sched = person("Scheduling", s.staff.scheduling), conf = person("Conflict checks", s.staff.conflicts), bill = person("Billing", s.staff.billing);
    var paras = [0, 1].map(function (i) { return person("Paralegal " + (i + 1), s.staff.paralegals[i] || {}); });
    f.appendChild(h("h2", { text: "Sorting" }));
    var court = field("Court senders", s.courtSenders.join(", "), "Any sender containing one of these goes to Today.");
    var gov = field("Government domains", s.governmentDomains.join(", "), "Prosecutors and agencies. These go to Needs your judgment.");
    f.appendChild(h("h2", { text: "Folders" }));
    var follow = field("Follow-up folder", s.followUpFolder), intake = field("New-inquiry folder", s.intakeFolder);
    var rules = h("textarea", { "aria-label": "Folder rules" });
    rules.value = s.folderRules.map(function (r) { return r.match + " => " + r.folder; }).join("\n");
    f.appendChild(h("label", null, "Folder rules", h("p", { class: "hint", text: "One per line: word in sender or subject => folder name" }), rules));

    function read() {
      function list(x) { return x.value.split(",").map(function (y) { return y.trim(); }).filter(Boolean); }
      s.clientId = clientId.value.trim(); s.tenantId = tenantId.value.trim();
      s.staff = { scheduling: sched(), conflicts: conf(), billing: bill(), paralegals: paras.map(function (g) { return g(); }) };
      s.courtSenders = list(court); s.governmentDomains = list(gov);
      s.followUpFolder = follow.value.trim(); s.intakeFolder = intake.value.trim();
      s.folderRules = rules.value.split("\n").map(function (line) {
        var i = line.indexOf("=>"); if (i < 0) return null;
        return { match: line.slice(0, i).trim(), folder: line.slice(i + 2).trim() };
      }).filter(function (r) { return r && r.match && r.folder; });
    }
    function applied(msg) {
      S.pca = null; saveSettings(); S.msgs.forEach(compute); sortMsgs(); toast(msg);
      if (!S.msgs.length && !needsSetup()) loadAll();
    }
    var file = h("input", { type: "file", accept: ".json,application/json", "aria-label": "Settings file" });
    file.addEventListener("change", function () {
      var fr = new FileReader();
      fr.onload = function () {
        try {
          var raw = JSON.parse(fr.result), keepId = S.settings.clientId, keepTenant = S.settings.tenantId, keepDomain = S.settings.myDomain;
          S.settings = R.mergeSettings(Object.assign({}, S.settings, raw));
          if (!S.settings.clientId) S.settings.clientId = keepId;
          if (!S.settings.tenantId) S.settings.tenantId = keepTenant;
          S.settings.myDomain = keepDomain;
          applied("Settings imported."); render();
        } catch (e) { toast("That file is not a settings file.", null, true); }
      };
      if (file.files[0]) fr.readAsText(file.files[0]);
    });
    f.appendChild(h("div", { class: "toolbar", style: "margin-top:14px" }, btn("Save", function () { read(); applied("Saved."); }, "primary")));
    f.appendChild(h("h2", { text: "Import or reset" }));
    f.appendChild(h("label", null, "Import a settings file", file));
    var n = Object.keys(s.senderTiers || {}).length;
    f.appendChild(h("p", { class: "hint", text: n + " sender rule" + (n === 1 ? "" : "s") + " saved." }));
    if (n) f.appendChild(btn("Clear sender rules", function () { s.senderTiers = {}; applied("Sender rules cleared."); render(); }));
    v.appendChild(f);
  }

  function render() {
    var v = $("#view"), top = v.scrollTop;
    v.textContent = "";
    [].forEach.call(document.querySelectorAll("#tabs button"), function (b) {
      b.setAttribute("aria-selected", String(b.getAttribute("data-tab") === S.tab));
    });
    if (S.tab === "inbox") renderInbox(v);
    else if (S.tab === "email") renderEmail(v);
    else renderSettings(v);
    v.scrollTop = top;
  }
  function setTab(tab) {
    S.tab = tab; S.confirmTag = false; render(); $("#view").scrollTop = 0;
    if (tab === "email") loadCurrent();
  }

  // ---------- start ----------
  function start(info) {
    S.demo = !(info && info.host) || /[?&]demo=1/.test(location.search);
    if (S.demo) {
      S.settings = R.mergeSettings(Object.assign({}, Demo.settings, { myDomain: Demo.domain }));
      var b = $("#banner"); b.hidden = false; b.textContent = "Demo with made-up emails. Nothing here touches a real mailbox.";
    } else {
      loadSettings();
      try { S.settings.myDomain = (Office.context.mailbox.userProfile.emailAddress.split("@")[1] || "").toLowerCase(); } catch (e) { /* ignore */ }
      try {
        Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, function () {
          if (S.tab === "email") loadCurrent();
        });
      } catch (e) { /* older Outlook: the pane still works for the open email */ }
    }
    [].forEach.call(document.querySelectorAll("#tabs button"), function (b) {
      b.addEventListener("click", function () { setTab(b.getAttribute("data-tab")); });
    });
    render();
    loadAll();
  }

  if (window.Office && Office.onReady) Office.onReady(start);
  else start(null);
})();
