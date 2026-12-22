/* Inbox Desk: sorting and folder-matching rules.
   Pure logic with no Outlook or network calls, so it can be tested on its own. */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.Rules = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  // The five tiers. "name" is the Outlook category applied to each email.
  var TIERS = [
    { n: 1, name: "1 Today", title: "Today", color: "Preset0" },
    { n: 2, name: "2 Needs me", title: "Needs your judgment", color: "Preset1" },
    { n: 3, name: "3 Quick reply", title: "Quick replies", color: "Preset4" },
    { n: 4, name: "4 Hand off", title: "Hand off", color: "Preset7" },
    { n: 5, name: "5 Read or ignore", title: "Read or ignore", color: "Preset12" }
  ];

  var DEFAULTS = {
    clientId: "",
    tenantId: "",
    myDomain: "",
    staff: {
      scheduling: { name: "", email: "" },
      conflicts: { name: "", email: "" },
      billing: { name: "", email: "" },
      paralegals: [{ name: "", email: "" }, { name: "", email: "" }]
    },
    courtSenders: ["uscourts.gov", "wicourts.gov", "cmecf"],
    governmentDomains: ["usdoj.gov", "da.wi.gov", "doj.state.wi.us"],
    folderRules: [],          // [{ match: "clio", folder: "AAA-CLIO" }]
    followUpFolder: "",
    intakeFolder: "",
    senderTiers: {},          // { "someone@example.com": 2 }
    agingDays: 3
  };

  function mergeSettings(raw) {
    var s = JSON.parse(JSON.stringify(DEFAULTS));
    raw = raw || {};
    Object.keys(raw).forEach(function (k) {
      if (k === "staff" && raw.staff) {
        ["scheduling", "conflicts", "billing"].forEach(function (r) {
          if (raw.staff[r]) s.staff[r] = { name: raw.staff[r].name || "", email: raw.staff[r].email || "" };
        });
        if (Array.isArray(raw.staff.paralegals)) {
          s.staff.paralegals = raw.staff.paralegals.map(function (p) {
            return { name: p.name || "", email: p.email || "" };
          });
        }
      } else if (raw[k] !== undefined && raw[k] !== null) {
        s[k] = raw[k];
      }
    });
    return s;
  }

  // ---------- small helpers ----------

  function tokens(text) {
    return (String(text || "").toLowerCase().replace(/['\u2019]s\b/g, "").match(/[a-z0-9]+/g)) || [];
  }

  // True when two words are identical or one letter apart.
  function withinOneEdit(a, b) {
    if (a === b) return true;
    var la = a.length, lb = b.length;
    if (Math.abs(la - lb) > 1) return false;
    var i = 0, j = 0, edits = 0;
    while (i < la && j < lb) {
      if (a[i] === b[j]) { i++; j++; continue; }
      if (++edits > 1) return false;
      if (la > lb) i++; else if (lb > la) j++; else { i++; j++; }
    }
    return edits + (la - i) + (lb - j) <= 1;
  }

  // 2 = exact word, 1 = close spelling, 0 = absent.
  function hasWord(tokenSet, tokenList, word) {
    if (tokenSet.has(word)) return 2;
    if (word.length < 6) return 0;
    for (var i = 0; i < tokenList.length; i++) {
      var t = tokenList[i];
      if (t[0] === word[0] && withinOneEdit(t, word)) return 1;
    }
    return 0;
  }

  function businessDaysBetween(from, to) {
    var d = new Date(from), end = new Date(to), n = 0;
    d.setHours(0, 0, 0, 0); end.setHours(0, 0, 0, 0);
    while (d < end) {
      d.setDate(d.getDate() + 1);
      var day = d.getDay();
      if (day !== 0 && day !== 6) n++;
    }
    return n;
  }

  function domainOf(address) {
    var i = String(address || "").lastIndexOf("@");
    return i < 0 ? "" : address.slice(i + 1).toLowerCase();
  }

  // ---------- tier rules ----------

  var RX = {
    courtSubject: /\b(activity in case|notice of electronic filing|notice of hearing|notice of docket activity)\b/i,
    bulkSender: /^(no-?reply|do-?not-?reply|newsletter|notifications?|news|marketing|mailer|updates?)@/i,
    bulkText: /\bunsubscribe\b|view (this email )?in (your )?browser/i,
    urgent: /\b(in custody|arrested|emergency|urgent|asap|time[- ]sensitive)\b/i,
    judgment: /\b(plea|offer|sentenc\w*|strategy|legal advice|grievance|complain\w*|disappoint\w*|upset|unacceptable|new lawyer|fire you|fee dispute)\b/i,
    scheduling: /\b(schedul\w*|reschedul\w*|availab\w*|find a time|what time works|calendar invite|set up a (call|meeting))\b/i,
    conflicts: /\bconflicts?( check)?\b/i,
    billing: /\b(invoice|billing|bill|payment|retainer|trust account|refund)\b/i,
    paralegal: /\b(discovery|records request|exhibits?|flash drives?|transcripts?|bates)\b/i,
    quickAck: /^\s*(thanks|thank you|got it|sounds good|great|perfect|will do|ok|okay)\b/i,
    intake: /\b(representation inquiry|potential new (client|matter)|looking for (an? )?(attorney|lawyer)|need (an? )?(attorney|lawyer))\b/i
  };

  function pickParalegal(msg, settings) {
    var list = (settings.staff.paralegals || []).filter(function (p) { return p.name; });
    var onThread = {};
    [msg.from].concat(msg.to || [], msg.cc || []).forEach(function (r) {
      if (r && r.address) onThread[r.address.toLowerCase()] = true;
    });
    var already = list.filter(function (p) { return p.email && onThread[p.email.toLowerCase()]; });
    return already.length ? already : list;
  }

  /* classify(msg, settings, now) -> { tier, reasons[], handoff, aged }
     msg: { subject, preview, from:{name,address}, to:[], cc:[], received, importance, focused } */
  function classify(msg, settings, now) {
    var addr = (msg.from && msg.from.address || "").toLowerCase();
    var dom = domainOf(addr);
    var text = (msg.subject || "") + " " + (msg.preview || "");
    var internal = !!settings.myDomain && dom === settings.myDomain.toLowerCase();
    var tier, reasons = [], handoff = null;

    var isCourt = (settings.courtSenders || []).some(function (c) {
      return c && addr.indexOf(String(c).toLowerCase()) >= 0;
    }) || RX.courtSubject.test(msg.subject || "");
    var isBulk = msg.focused === false || RX.bulkSender.test(addr) || RX.bulkText.test(msg.preview || "");
    var isGov = (settings.governmentDomains || []).some(function (g) {
      g = String(g).toLowerCase();
      return g && (dom === g || dom.slice(-(g.length + 1)) === "." + g);
    });

    if (settings.senderTiers && settings.senderTiers[addr]) {
      tier = settings.senderTiers[addr]; reasons.push("Your rule for this sender");
    } else if (isCourt) {
      tier = 1; reasons.push("Court notice");
    } else if (isBulk) {
      tier = 5; reasons.push("Newsletter or automated mail");
    } else if (RX.urgent.test(text) || msg.importance === "high") {
      tier = 1; reasons.push("Marked urgent");
    } else if (RX.judgment.test(text)) {
      tier = 2; reasons.push("Raises a judgment call");
    } else if (!internal && RX.scheduling.test(text)) {
      tier = 4; reasons.push("Scheduling");
      handoff = { what: "scheduling", people: [settings.staff.scheduling] };
    } else if (!internal && RX.billing.test(text)) {
      tier = 4; reasons.push("Billing");
      handoff = { what: "billing", people: [settings.staff.billing] };
    } else if (!internal && RX.intake.test(text)) {
      tier = 4; reasons.push("New inquiry: conflict check first");
      handoff = { what: "a conflict check", people: [settings.staff.conflicts] };
    } else if (!internal && RX.paralegal.test(text) && !isGov) {
      tier = 4; reasons.push("Paralegal work");
      handoff = { what: "this", people: pickParalegal(msg, settings) };
    } else if (isGov) {
      tier = 2; reasons.push("From the government");
    } else if (RX.quickAck.test(msg.preview || "") && (msg.preview || "").length < 200) {
      tier = 3; reasons.push("Short note; may need no reply");
    } else if (internal) {
      tier = 3; reasons.push("From the firm");
    } else {
      tier = 2; reasons.push("From someone outside the firm");
    }

    if (handoff) {
      handoff.people = (handoff.people || []).filter(function (p) { return p && p.name; });
      if (!handoff.people.length) handoff = null;
    }

    // Anything that needs action moves up one tier after waiting too long.
    var aged = false, waited = msg.received ? businessDaysBetween(msg.received, now || new Date()) : 0;
    if (tier >= 2 && tier <= 4 && waited >= (settings.agingDays || 3)) {
      tier -= 1; aged = true;
      reasons.push("Waiting " + waited + " business days");
    }
    return { tier: tier, reasons: reasons, handoff: handoff, aged: aged, waited: waited };
  }

  // ---------- folder matching ----------

  var STOP = { et: 1, al: 1, the: 1, and: 1, part: 1, of: 1, for: 1, inc: 1, llc: 1, stuff: 1 };

  function parseFolder(name) {
    var clean = String(name || "").toLowerCase().replace(/\(.*?\)/g, " ");
    var words = function (s) {
      return (s.replace(/['\u2019]s\b/g, "").match(/[a-z0-9]+/g) || []).filter(function (w) {
        return w.length >= 3 && !STOP[w];
      });
    };
    if (clean.indexOf(",") >= 0) {
      var parts = clean.split(",");
      var last = words(parts[0])[0], first = words(parts.slice(1).join(" "))[0];
      if (last && first) return { kind: "person", last: last, first: first };
      return { kind: "matter", words: words(parts[0]) };
    }
    return { kind: "matter", words: words(clean) };
  }

  function isAdminFolder(name) { return /^aaa/i.test(String(name || "").trim()); }

  /* suggestFolders(msg, folders, settings, history) -> [{ folder, strength, why }]
     folders: [{ id, name, path }]
     history: { thread: [folderId], sender: { folderId: count } }   (both optional)
     strength is "strong" or "possible". A last name alone is never "strong". */
  function suggestFolders(msg, folders, settings, history) {
    history = history || {};
    var byId = {}, byName = {};
    folders.forEach(function (f) { byId[f.id] = f; byName[f.name.toLowerCase()] = f; });
    var out = {}, order = [];
    function add(f, strength, why) {
      if (!f) return;
      if (!out[f.id]) { out[f.id] = { folder: f, strength: strength, why: why }; order.push(f.id); }
      else if (strength === "strong" && out[f.id].strength !== "strong") { out[f.id].strength = "strong"; out[f.id].why = why; }
    }

    // 1. Where the rest of this thread was already filed.
    (history.thread || []).forEach(function (id) {
      add(byId[id], "strong", "Earlier emails in this thread are filed here");
    });

    // 2. Your fixed rules (for example, Clio notices).
    var addrSubject = ((msg.from && msg.from.address) || "") + " " + (msg.subject || "");
    (settings.folderRules || []).forEach(function (r) {
      if (!r || !r.match || !r.folder) return;
      var rx; try { rx = new RegExp(r.match, "i"); } catch (e) { return; }
      if (rx.test(addrSubject)) add(byName[String(r.folder).toLowerCase()], "strong", "Your rule: " + r.match);
    });

    // 3. Names in the email.
    var list = tokens((msg.subject || "") + " " + ((msg.from && msg.from.name) || "") + " " + (msg.preview || ""));
    var set = new Set(list);
    folders.forEach(function (f) {
      if (isAdminFolder(f.name)) return;
      var p = parseFolder(f.name);
      if (p.kind === "person") {
        var l = hasWord(set, list, p.last);
        if (!l) return;
        if (set.has(p.first)) add(f, "strong", "Full name appears in this email");
        else add(f, "possible", "Last name only. Check before filing.");
      } else if (p.words.length) {
        var hits = p.words.filter(function (w) { return hasWord(set, list, w); });
        if (hits.length === p.words.length) add(f, "strong", "Matter name appears in this email");
        else if (hits.length && hits.length * 2 >= p.words.length && hits.some(function (w) { return w.length >= 5; })) {
          add(f, "possible", "Partial name match. Check before filing.");
        }
      }
    });

    // 4. Where mail from this sender usually goes.
    var counts = history.sender || {}, total = 0, top = null;
    Object.keys(counts).forEach(function (id) {
      if (!byId[id]) return;
      total += counts[id];
      if (!top || counts[id] > counts[top]) top = id;
    });
    if (top) {
      if (counts[top] >= 2 && counts[top] / total >= 0.6) add(byId[top], "strong", "You usually file this sender here");
      else add(byId[top], "possible", "Some mail from this sender is filed here");
    }

    // 5. New inquiries.
    if (settings.intakeFolder && RX.intake.test((msg.subject || "") + " " + (msg.preview || ""))) {
      add(byName[settings.intakeFolder.toLowerCase()], "possible", "Looks like a new inquiry");
    }

    var res = order.map(function (id) { return out[id]; });
    res.sort(function (a, b) {
      if (a.strength !== b.strength) return a.strength === "strong" ? -1 : 1;
      return 0;
    });
    return res.slice(0, 4);
  }

  return {
    TIERS: TIERS, DEFAULTS: DEFAULTS, mergeSettings: mergeSettings,
    classify: classify, suggestFolders: suggestFolders, parseFolder: parseFolder,
    businessDaysBetween: businessDaysBetween, withinOneEdit: withinOneEdit, tokens: tokens
  };
});
