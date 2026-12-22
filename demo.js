/* Inbox Desk demo data. Used only when the page is opened outside Outlook
   (or with ?demo=1). Every name and email below is made up. */
var Demo = (function () {
  "use strict";
  var now = Date.now(), H = 3600e3, D = 24 * H, n = 0;
  var folders = [
    { id: "f-okafor", displayName: "Okafor, Daniel" }, { id: "f-lindqvist", displayName: "Lindqvist, Mara" },
    { id: "f-lindquist", displayName: "Lindquist, Peter" }, { id: "f-harbor", displayName: "Harbor Mills" },
    { id: "f-clio", displayName: "AAA-CLIO" }, { id: "f-follow", displayName: "AAA-FOLLOW UP" },
    { id: "f-intake", displayName: "AAA--intake cases" }, { id: "f-cle", displayName: "AAA-CLE" }
  ];
  function m(fromName, fromAddr, subject, preview, ageMs, extra) {
    n++;
    return Object.assign({
      id: "m" + n, conversationId: "c" + n, subject: subject, bodyPreview: preview,
      from: { emailAddress: { name: fromName, address: fromAddr } },
      toRecipients: [{ emailAddress: { name: "You", address: "you@examplefirm.com" } }], ccRecipients: [],
      receivedDateTime: new Date(now - ageMs).toISOString(), importance: "normal",
      inferenceClassification: "focused", categories: [], parentFolderId: "inbox"
    }, extra || {});
  }
  var msgs = [
    m("CMECF Mail", "cmecf@ca7.uscourts.gov", "25-0000 USA v. Daniel Okafor \"Order\"", "Notice of Docket Activity. The following transaction was entered.", 1 * H, { inferenceClassification: "other" }),
    m("Pat Reyes", "pat.reyes@usdoj.gov", "Okafor: revised plea offer", "Daniel Okafor's revised offer is attached. Let me know by Friday.", 3 * H),
    m("Mara Lindqvist", "mara.l@example.com", "Checking in", "Hi, I wanted to ask whether there is any news on my case.", 4 * D),
    m("Jordan Avery", "javery@examplefirm.com", "Sam Whitlow", "Nothing in the system. Any conflicts?", 2 * H),
    m("Dana Cho", "dcho@example.org", "Call next week", "Can we find a time next week to talk about Harbor Mills?", 5 * H),
    m("Lee Marsh", "lee@example.net", "Invoice question", "I have a question about my last invoice and the payment date.", 6 * H),
    m("Court Reporter", "office@reporters.example", "Lindquist transcript", "The transcript you ordered is ready.", 26 * H),
    m("Ravi Shah", "ravi@example.com", "Legal representation inquiry", "I am looking for an attorney for my brother.", 7 * H),
    m("Clio", "notifications@clio.com", "1 bill submitted for approval", "A bill is waiting. Unsubscribe from these notices.", 8 * H, { inferenceClassification: "other" }),
    m("Bar Journal", "newsletter@barjournal.example", "This week in the courts", "View this email in your browser.", 30 * H, { inferenceClassification: "other" })
  ];
  // Earlier mail already filed, so thread and sender history have something to find.
  var filed = [
    { id: "x1", conversationId: "c2", parentFolderId: "f-okafor", from: "pat.reyes@usdoj.gov" },
    { id: "x2", conversationId: "c90", parentFolderId: "f-lindqvist", from: "mara.l@example.com" },
    { id: "x3", conversationId: "c91", parentFolderId: "f-lindqvist", from: "mara.l@example.com" }
  ];
  var well = { inbox: "inbox", sentitems: "sent", drafts: "drafts", deleteditems: "deleted", junkemail: "junk", archive: "archive", outbox: "outbox" };

  function find(id) { return msgs.filter(function (x) { return x.id === id; })[0]; }

  function handle(path, opts) {
    opts = opts || {};
    var method = opts.method || "GET", p = decodeURIComponent(path.replace(/^https:\/\/graph\.microsoft\.com\/v1\.0/, "")), mm;
    if (p === "/$batch") {
      return Promise.all(opts.body.requests.map(function (r) {
        return handle(r.url, { method: r.method, body: r.body }).then(
          function (b) { return { id: r.id, status: 200, body: b }; },
          function (e) { return { id: r.id, status: 404, body: { error: { message: String(e.message) } } }; });
      })).then(function (responses) { return { responses: responses }; });
    }
    return new Promise(function (resolve, reject) {
      if ((mm = p.match(/^\/me\/mailFolders\/(\w+)\?\$select=id$/))) return well[mm[1]] ? resolve({ id: well[mm[1]] }) : reject(new Error("not found"));
      if (/^\/me\/mailFolders\?/.test(p)) return resolve({ value: [
        { id: "inbox", displayName: "Inbox", childFolderCount: folders.length }, { id: "sent", displayName: "Sent Items", childFolderCount: 0 },
        { id: "drafts", displayName: "Drafts", childFolderCount: 0 }, { id: "deleted", displayName: "Deleted Items", childFolderCount: 0 }] });
      if (/^\/me\/mailFolders\/inbox\/childFolders/.test(p)) {
        if (method === "POST") { var f = { id: "f-new" + (++n), displayName: opts.body.displayName, childFolderCount: 0 }; folders.push(f); return resolve(f); }
        return resolve({ value: folders.map(function (x) { return Object.assign({ childFolderCount: 0 }, x); }) });
      }
      if (/^\/me\/mailFolders\/inbox\/messages/.test(p)) return resolve({ value: msgs.filter(function (x) { return x.parentFolderId === "inbox"; }) });
      if ((mm = p.match(/^\/me\/messages\?\$filter=conversationId eq '([^']*)'/))) {
        return resolve({ value: filed.concat(msgs).filter(function (x) { return x.conversationId === mm[1]; }).map(function (x) { return { id: x.id, parentFolderId: x.parentFolderId }; }) });
      }
      if ((mm = p.match(/^\/me\/messages\?\$search="from:([^"]*)"/))) {
        return resolve({ value: filed.filter(function (x) { return x.from === mm[1]; }).map(function (x) { return { id: x.id, parentFolderId: x.parentFolderId }; }) });
      }
      if ((mm = p.match(/^\/me\/messages\/([^\/?]+)\/move$/))) {
        var a = find(mm[1]); if (!a) return reject(new Error("Message not found"));
        a.parentFolderId = opts.body.destinationId; return resolve({ id: a.id });
      }
      if ((mm = p.match(/^\/me\/messages\/([^\/?]+)\/createForward$/))) return resolve({ id: "draft" + (++n) });
      if ((mm = p.match(/^\/me\/messages\/([^\/?]+)/))) {
        var b = find(mm[1]); if (!b) return reject(new Error("Message not found"));
        if (method === "PATCH") b.categories = opts.body.categories;
        return resolve(b);
      }
      reject(new Error("Demo does not handle " + p));
    });
  }
  return { handle: handle, firstId: function () { return msgs[0].id; }, domain: "examplefirm.com",
    settings: { staff: { scheduling: { name: "Robin Vale", email: "rvale@examplefirm.com" }, conflicts: { name: "Robin Vale", email: "rvale@examplefirm.com" },
      billing: { name: "Alex Stone", email: "astone@examplefirm.com" }, paralegals: [{ name: "Sam Ortiz", email: "sortiz@examplefirm.com" }, { name: "Kim Park", email: "kpark@examplefirm.com" }] },
      folderRules: [{ match: "clio", folder: "AAA-CLIO" }], followUpFolder: "AAA-FOLLOW UP", intakeFolder: "AAA--intake cases" } };
})();
