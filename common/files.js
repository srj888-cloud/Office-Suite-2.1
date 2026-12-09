/* e-Office Suite 2.1 - Files (the Files tab of index.html).

   Every draft has a file number (File No.: Letter, RTI and Circular keep it
   as data.refNumber, Proceedings as data.orderNumber). The Files tab groups
   the drafts by that number, so one eOffice file shows all its drafts, and
   keeps a description, an Open / Closed status and a planner for each file.

   Matching ignores spaces, capitals and leading zeros, and uses only the
   file-number part of the field: "gcudm / 0100 / 2026 - a1 (2)" belongs to
   GCUDM/100/2026-A1. A number in another format is grouped by its exact
   text (in capitals).

   The planner is the list of steps of the file (for example Convene
   purchase committee meeting → Administrative Sanction → ... → Payment).
   A step is ticked done (with the date), may be linked to one of the
   file's drafts, and may name the app its draft is written in, so that
   "✍ Draft" opens a new draft there with the File No. filled in. A new
   draft started from a step is linked to it when it is first saved
   (common/drafts.js). Ready-made step lists ("plans") are kept as text,
   edited in Settings → File plans.

   The reminder diary of a file: "a letter went out on 03-12, remind me on
   18-12 if no reply has come". A reminder is closed with "Reply received"
   (or moved on with "+7 days"). The Home tab lists the reminders that are
   due, overdue or due within 3 days, and its badge counts the due ones.

   Kept in this browser, apart from the drafts:
     localStorage "os21_files"       [{ key, fileNo, description, status,
                                       steps: [{ id, title, app, done,
                                                 draftId }],
                                       reminders: [{ id, text, draftId,
                                                     sent, due, closed }],
                                       created, updated }]
                                     (dates are "YYYY-MM-DD"; closed is the
                                     day the reply came, "" while open)
     localStorage "os21_file_plans"  the plans: "# Name" starts a plan, one
                                     step per line, "| Letter" (Proceedings,
                                     Circular, RTI) names the step's app
   A file has a record only once it is given a description, steps or a
   status; a file that only has drafts needs none. Deleting a draft never
   deletes a file. The drafts backup file carries both (common/drafts.js).

   index.html: OfficeFiles.mount(el, { openDraft(id), openNote(id),
                 newDraft({ tab, template, fileNo, fileStep }) }),
               OfficeFiles.show(key?), OfficeFiles.renderPlansEditor(el),
               OfficeFiles.mountHome(el, { openFile(key), onCount(n) }),
               OfficeFiles.renderHome()
*/
var OfficeFiles = (function () {
  "use strict";

  var KEY = "os21_files";
  var PLANS_KEY = "os21_file_plans";
  var NONE = "__none__"; // the page of drafts without a file number
  var FORMAT = /([A-Za-z][A-Za-z.]*)\s*\/\s*(\d+)\s*\/\s*(\d{4})\s*-\s*([A-Za-z]+\s*\d*)/;

  // the tabs a step's draft can be written in, and the app (draft store name) of each
  var APPS = { letter: "Letter", proceedings: "Proceedings", circular: "Circular", rti: "RTI" };
  var DRAFT_APP = { letter: "letter", proceedings: "proceedings", circular: "notice", rti: "letter" };

  var STARTER_PLANS = [
    "# Purchase of equipment",
    "Convene purchase committee meeting | Proceedings",
    "Issue Administrative Sanction | Proceedings",
    "Tender / Quotation Notice | Circular",
    "Purchase Sanction | Proceedings",
    "Supply Order | Letter",
    "Payment",
    "",
    "# Fund received",
    "Acknowledge receipt of the fund | Letter",
    "Issue Administrative Sanction | Proceedings",
    "Utilise the fund",
    "Send the Utilisation Certificate | Letter",
    "",
    "# Constitution of a committee",
    "Proceedings constituting the committee | Proceedings",
    "Communicate to the members | Circular",
    "Conduct the meeting and record the minutes",
    "",
    "# RTI application",
    "Register the application and fee",
    "Transfer under Section 6(3), if needed | RTI",
    "Reply within 30 days | RTI",
    "First appeal period (30 days) over",
  ].join("\n");

  var root = null;
  var opts = {};
  var view = {
    file: null,
    filter: "open",
    section: "all",
    q: "",
    adding: false,
    editing: false, // the planner's edit mode
    write: null, // the step whose "✍ Draft" choices are open
    writeTab: null,
    rem: null, // the reminder form: { id } to edit, { draftId } for a despatched draft, {} for a new one
    remClosed: false, // show the closed reminders
  };
  var home = null; // the Home tab's reminder list: { el, openFile, onCount }
  var groups = []; // [{ key, fileNo, rec, drafts, last }]
  var noNumber = [];
  var saveTimer = null;

  /* ── store ── */
  function read() {
    try {
      var l = JSON.parse(localStorage.getItem(KEY) || "[]");
      return Array.isArray(l) ? l : [];
    } catch (e) {
      return [];
    }
  }

  function write(list) {
    localStorage.setItem(KEY, JSON.stringify(list));
    renderHome();
  }

  // changes (or creates) the record of a file
  function update(key, fileNo, changes) {
    var list = read();
    var rec = null;
    for (var i = 0; i < list.length; i++) if (list[i].key === key) rec = list[i];
    var now = Date.now();
    if (!rec) {
      rec = { key: key, fileNo: fileNo || key, description: "", status: "open", created: now };
      list.push(rec);
    }
    Object.keys(changes || {}).forEach(function (k) {
      rec[k] = changes[k];
    });
    rec.updated = now;
    write(list);
    return rec;
  }

  function removeRec(key) {
    write(
      read().filter(function (r) {
        return r.key !== key;
      }),
    );
  }

  function newId() {
    return Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
  }

  /* ── plans ── */
  function plansText() {
    var t = null;
    try {
      t = localStorage.getItem(PLANS_KEY);
    } catch (e) {}
    return t == null ? STARTER_PLANS : t;
  }

  function appOf(name) {
    var n = String(name || "").trim().toLowerCase();
    if (/^letter/.test(n)) return "letter";
    if (/^proceeding/.test(n)) return "proceedings";
    if (/^(circular|notice)/.test(n)) return "circular";
    if (/^rti/.test(n)) return "rti";
    return "";
  }

  // [{ name, steps: [{ title, app }] }]
  function plans() {
    var out = [];
    var cur = null;
    plansText()
      .split(/\r?\n/)
      .forEach(function (line) {
        var l = line.trim();
        if (!l) return;
        if (l.charAt(0) === "#") {
          cur = { name: l.replace(/^#+\s*/, "") || "Plan", steps: [] };
          out.push(cur);
          return;
        }
        if (!cur) {
          cur = { name: "Plan", steps: [] };
          out.push(cur);
        }
        var bar = l.lastIndexOf("|");
        var app = bar === -1 ? "" : appOf(l.slice(bar + 1));
        var title = (bar === -1 || !app ? l : l.slice(0, bar)).trim();
        if (title) cur.steps.push({ title: title, app: app });
      });
    return out.filter(function (p) {
      return p.steps.length;
    });
  }

  /* ── file numbers ── */
  // the key a file number is grouped by ("" when there is none)
  function normalize(raw) {
    var s = String(raw == null ? "" : raw).replace(/\s+/g, " ").trim();
    if (!s) return "";
    var m = FORMAT.exec(s);
    if (m) {
      return (
        m[1].replace(/\.$/, "") + "/" + parseInt(m[2], 10) + "/" + m[3] + "-" + m[4].replace(/\s+/g, "")
      ).toUpperCase();
    }
    return s.toUpperCase();
  }

  function isEofficeFormat(raw) {
    return FORMAT.test(String(raw || ""));
  }

  // the section at the end of the number: GCUDM/100/2026-A1 -> A1
  function sectionOf(key) {
    var m = /\/\d{4}-([A-Z]+\d*)$/.exec(key);
    return m ? m[1] : "";
  }

  function fileNoOfDraft(d) {
    var x = (d && d.data) || {};
    return x.refNumber || x.orderNumber || "";
  }

  /* ── loading ── */
  function load() {
    var D = window.OfficeDrafts;
    var drafts = D ? D.list() : Promise.resolve([]);
    return drafts.then(
      function (list) {
        build(list);
      },
      function () {
        build([]);
      },
    );
  }

  function build(drafts) {
    var byKey = {};
    read().forEach(function (r) {
      byKey[r.key] = { key: r.key, fileNo: r.fileNo || r.key, rec: r, drafts: [], last: r.updated || 0 };
    });
    noNumber = [];
    drafts.forEach(function (d) {
      var k = normalize(fileNoOfDraft(d));
      if (!k) {
        noNumber.push(d);
        return;
      }
      var g = byKey[k];
      if (!g) g = byKey[k] = { key: k, fileNo: k, rec: null, drafts: [], last: 0 };
      g.drafts.push(d);
      g.last = Math.max(g.last, d.updated || 0);
    });
    groups = Object.keys(byKey)
      .map(function (k) {
        return byKey[k];
      })
      .sort(function (a, b) {
        return b.last - a.last;
      });
  }

  function statusOf(g) {
    return g.rec && g.rec.status === "closed" ? "closed" : "open";
  }

  function stepsOf(g) {
    return (g && g.rec && Array.isArray(g.rec.steps) && g.rec.steps) || [];
  }

  function nextStep(steps) {
    for (var i = 0; i < steps.length; i++) if (!steps[i].done) return steps[i];
    return null;
  }

  function findGroup(key) {
    for (var i = 0; i < groups.length; i++) if (groups[i].key === key) return groups[i];
    return null;
  }

  function draftIn(g, id) {
    if (!id) return null;
    for (var i = 0; i < g.drafts.length; i++) if (g.drafts[i].id === id) return g.drafts[i];
    return null;
  }

  /* ── drawing ── */
  // a draft's title without the office name in front (drafts.js)
  function dTitle(t) {
    return window.OfficeDrafts && OfficeDrafts.shortTitle ? OfficeDrafts.shortTitle(t) : t;
  }

  function esc(s) {
    return window.OfficeDrafts
      ? OfficeDrafts.esc(s)
      : String(s == null ? "" : s).replace(/[&<>"]/g, function (c) {
          return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c];
        });
  }

  function when(t) {
    return window.OfficeDrafts ? OfficeDrafts.when(t) : "";
  }

  function today() {
    var d = new Date();
    return d.getFullYear() + "-" + ("0" + (d.getMonth() + 1)).slice(-2) + "-" + ("0" + d.getDate()).slice(-2);
  }

  function parseIso(iso) {
    var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso || "");
    return m ? new Date(+m[1], +m[2] - 1, +m[3]) : null;
  }

  function isoOf(d) {
    return d.getFullYear() + "-" + ("0" + (d.getMonth() + 1)).slice(-2) + "-" + ("0" + d.getDate()).slice(-2);
  }

  function addDays(iso, n) {
    var d = parseIso(iso) || new Date();
    d.setDate(d.getDate() + n);
    return isoOf(d);
  }

  // days from today to the date (negative: in the past)
  function daysUntil(iso) {
    var d = parseIso(iso);
    if (!d) return 0;
    var t = parseIso(today());
    return Math.round((d - t) / 86400000);
  }

  /* ── reminders ── */
  function remindersOf(g) {
    return (g && g.rec && Array.isArray(g.rec.reminders) && g.rec.reminders) || [];
  }

  // overdue / today / soon (within 3 days) / later / closed
  function remState(r) {
    if (r.closed) return "closed";
    var n = daysUntil(r.due);
    return n < 0 ? "overdue" : n === 0 ? "today" : n <= 3 ? "soon" : "later";
  }

  function remWhen(r) {
    var n = daysUntil(r.due);
    if (n < 0) return "overdue " + -n + " day" + (n === -1 ? "" : "s");
    if (n === 0) return "due today";
    return "in " + n + " day" + (n === 1 ? "" : "s");
  }

  // the date column, as in Schedules: "Overdue 3 days" over the date, or the date over "in 5 days"
  function whenHtml(r) {
    var st = remState(r);
    var w = remWhen(r);
    if (st === "closed") return "<strong>" + showDate(r.due) + "</strong><small>closed</small>";
    if (st === "overdue" || st === "today") {
      return "<strong>" + w.charAt(0).toUpperCase() + w.slice(1) + "</strong><small>" + showDate(r.due) + "</small>";
    }
    return "<strong>" + showDate(r.due) + "</strong><small>" + w + "</small>";
  }

  function byDue(a, b) {
    return String(a.due).localeCompare(String(b.due));
  }

  // every open reminder of every file: [{ r, rec }]
  function openReminders() {
    var out = [];
    read().forEach(function (rec) {
      (Array.isArray(rec.reminders) ? rec.reminders : []).forEach(function (r) {
        if (!r.closed && parseIso(r.due)) out.push({ r: r, rec: rec });
      });
    });
    return out.sort(function (a, b) {
      return byDue(a.r, b.r);
    });
  }

  function showDate(iso) {
    var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso || "");
    return m ? m[3] + "-" + m[2] + "-" + m[1] : "";
  }

  function show(key) {
    flush();
    if (key !== undefined) {
      view.file = key || null;
      view.adding = false;
      view.editing = false;
      view.write = null;
      view.rem = null;
    }
    load().then(paint);
  }

  function paint() {
    if (!root) return;
    // opened by its number (an app's "📁 File") before it has a saved draft or a record
    if (view.file && view.file !== NONE && !findGroup(view.file)) {
      groups.unshift({ key: view.file, fileNo: view.file, rec: null, drafts: [], last: 0 });
    }
    if (view.file && (view.file === NONE || findGroup(view.file))) paintFile();
    else {
      view.file = null;
      paintList();
    }
  }

  function chip(act, value, label, count, on) {
    return (
      '<button type="button" class="sc-chip" data-act="' + act + '" data-v="' + esc(value) +
      '" aria-pressed="' + on + '">' + esc(label) + " <span>" + count + "</span></button>"
    );
  }

  function paintList() {
    var counts = { open: 0, closed: 0 };
    var sections = {};
    groups.forEach(function (g) {
      counts[statusOf(g)]++;
      var s = sectionOf(g.key);
      if (s) sections[s] = (sections[s] || 0) + 1;
    });
    if (view.section !== "all" && !sections[view.section]) view.section = "all";

    var words = view.q.toLowerCase().split(/\s+/).filter(Boolean);
    var shown = groups.filter(function (g) {
      if (view.filter !== "all" && statusOf(g) !== view.filter) return false;
      if (view.section !== "all" && sectionOf(g.key) !== view.section) return false;
      if (!words.length) return true;
      var text = (
        g.fileNo + " " + ((g.rec && g.rec.description) || "") + " " +
        g.drafts.map(function (d) {
          return d.title;
        }).join(" ") + " " +
        stepsOf(g).map(function (s) {
          return s.title;
        }).join(" ")
      ).toLowerCase();
      return words.every(function (w) {
        return text.indexOf(w) !== -1;
      });
    });

    var secKeys = Object.keys(sections).sort();
    var html =
      '<div class="sc-head"><h2 id="flTitle">📁 Files</h2>' +
      '<div class="sc-tools">' +
      '<input type="search" class="draft-search" id="flSearch" aria-label="Search files" value="' + esc(view.q) + '" />' +
      '<button type="button" class="btn-sm btn-upload" data-act="new">+ New file</button>' +
      "</div></div>" +
      '<p class="fl-hint">Drafts are grouped by their <strong>File No.</strong> Search by file number, description, draft title or step.</p>' +
      (view.adding ? newForm() : "") +
      '<div class="sc-filters" role="group" aria-label="Show">' +
      chip("filter", "open", "Open", counts.open, view.filter === "open") +
      chip("filter", "closed", "Closed", counts.closed, view.filter === "closed") +
      chip("filter", "all", "All", groups.length, view.filter === "all") +
      (secKeys.length > 1
        ? '<span class="fl-sep" aria-hidden="true"></span>' +
          chip("section", "all", "All sections", groups.length, view.section === "all") +
          secKeys
            .map(function (s) {
              return chip("section", s, s, sections[s], view.section === s);
            })
            .join("")
        : "") +
      "</div>" +
      '<ul class="fl-list">' +
      shown.map(fileRow).join("") +
      (noNumber.length && view.filter !== "closed" && view.section === "all" && !words.length
        ? '<li><button type="button" class="fl-row fl-none" data-act="open" data-v="' + NONE + '">' +
          '<span class="fl-no">No file number</span>' +
          '<span class="fl-mid"><span class="fl-desc fl-muted">Drafts with an empty File No.</span></span>' +
          '<span class="fl-meta">' + noNumber.length + " draft" + (noNumber.length === 1 ? "" : "s") + "</span></button></li>"
        : "") +
      "</ul>" +
      '<p class="rd-note" id="flNote" role="status">' +
      (!groups.length
        ? "No files yet. A file appears here as soon as a draft has a File No., or make one with + New file."
        : !shown.length
          ? "No file matches."
          : "") +
      "</p>";
    root.innerHTML = html;
    var s = document.getElementById("flSearch");
    s.addEventListener("input", function () {
      view.q = s.value;
      paintListKeepFocus();
    });
    if (view.adding) {
      var no = document.getElementById("flNewNo");
      if (no) no.focus();
    }
  }

  function progressDots(steps) {
    return steps
      .map(function (s) {
        return s.done ? "●" : "○";
      })
      .join("");
  }

  function fileRow(g) {
    var desc = g.rec && g.rec.description;
    var closed = statusOf(g) === "closed";
    var steps = stepsOf(g);
    var done = steps.filter(function (s) {
      return s.done;
    }).length;
    var next = nextStep(steps);
    var plan = steps.length
      ? '<span class="fl-plan"><span class="fl-dots" aria-hidden="true">' + progressDots(steps) + "</span> " +
        done + " of " + steps.length + (next ? " · Next: " + esc(next.title) : " · all done") + "</span>"
      : "";
    return (
      '<li><button type="button" class="fl-row' + (closed ? " fl-closed" : "") + '" data-act="open" data-v="' + esc(g.key) + '">' +
      '<span class="fl-no">' + esc(g.fileNo) + "</span>" +
      '<span class="fl-mid"><span class="fl-desc' + (desc ? "" : " fl-muted") + '">' + esc(desc || "No description yet") + "</span>" +
      plan + "</span>" +
      '<span class="fl-meta">' + dueBadge(g) + g.drafts.length + " draft" + (g.drafts.length === 1 ? "" : "s") +
      (g.last ? " · " + esc(when(g.last)) : "") + (closed ? " · Closed" : "") + "</span>" +
      "</button></li>"
    );
  }

  function dueBadge(g) {
    var due = remindersOf(g).filter(function (r) {
      var s = remState(r);
      return s === "overdue" || s === "today";
    }).length;
    return due ? '<span class="fl-due" title="Reminders due or overdue">⏰ ' + due + " due</span> " : "";
  }

  // redraw while typing in the search box, keeping the cursor there
  function paintListKeepFocus() {
    var pos = document.getElementById("flSearch").selectionStart;
    paintList();
    var s = document.getElementById("flSearch");
    s.focus();
    try {
      s.setSelectionRange(pos, pos);
    } catch (e) {}
  }

  function planOptions() {
    return plans()
      .map(function (p, i) {
        return '<option value="' + i + '">' + esc(p.name) + " (" + p.steps.length + " steps)</option>";
      })
      .join("");
  }

  function newForm() {
    var po = planOptions();
    return (
      '<form class="sc-form fl-form" id="flNewForm" autocomplete="off">' +
      '<label for="flNewNo">File No. <small>(as in eOffice, for example GCUDM/100/2026-A1)</small></label>' +
      '<input type="text" id="flNewNo" required />' +
      '<label for="flNewDesc">Description</label>' +
      '<textarea id="flNewDesc" rows="2"></textarea>' +
      '<label for="flNewPlan">Plan</label>' +
      '<select id="flNewPlan"><option value="">No plan (add steps later)</option>' + po + "</select>" +
      '<div class="sc-form-actions">' +
      '<button type="submit" class="btn-sm btn-sample">Create file</button>' +
      '<button type="button" class="btn-sm btn-outline" data-act="cancel">Cancel</button>' +
      '<span class="rd-note error" id="flNewMsg" role="status"></span>' +
      "</div></form>"
    );
  }

  function draftRows(list, withDespatch) {
    var D = window.OfficeDrafts;
    var apps = { letter: "Letter", proceedings: "Proceedings", notice: "Circular" };
    return list
      .slice()
      .sort(function (a, b) {
        return (b.updated || 0) - (a.updated || 0);
      })
      .map(function (d) {
        var hasNote = window.OfficeNotes && OfficeNotes.hasNote(d.id);
        return (
          '<li class="rd-item">' +
          '<span class="rd-icon" aria-hidden="true">' + ((D && D.APP_ICONS[d.app]) || "") + "</span>" +
          '<span class="rd-info"><strong title="' + esc(d.title) + '">' + esc(dTitle(d.title)) + "</strong>" +
          "<small>" + esc(apps[d.app] || d.app) + " · " + esc(when(d.updated)) +
          (hasNote ? " · 📝 has a note" : "") + "</small></span>" +
          '<button type="button" class="btn-sm btn-upload" data-act="draft" data-v="' + esc(d.id) + '">Open</button>' +
          '<button type="button" class="btn-sm btn-outline" data-act="note" data-v="' + esc(d.id) + '">📝 Note</button>' +
          (withDespatch
            ? '<button type="button" class="btn-sm btn-outline" data-act="despatch" data-v="' + esc(d.id) +
              '" title="This letter went out: remind me if no reply comes">📮 Despatched</button>'
            : "") +
          "</li>"
        );
      })
      .join("");
  }

  function paintFile() {
    var back = '<button type="button" class="fl-back" data-act="back">← All files</button>';
    if (view.file === NONE) {
      root.innerHTML =
        back +
        '<div class="fl-top"><h2 id="flTitle">No file number</h2></div>' +
        '<p class="fl-hint">These drafts have an empty File No. Type the file number in a draft to move it into its file.</p>' +
        '<ul class="rd-list">' + draftRows(noNumber) + "</ul>";
      return;
    }
    var g = findGroup(view.file);
    var closed = statusOf(g) === "closed";
    var desc = (g.rec && g.rec.description) || "";
    root.innerHTML =
      back +
      '<div class="fl-top">' +
      '<h2 id="flTitle">📁 ' + esc(g.fileNo) + "</h2>" +
      '<span class="fl-badge' + (closed ? " fl-badge-closed" : "") + '">' + (closed ? "Closed" : "Open") + "</span>" +
      '<span class="fl-top-acts">' +
      '<button type="button" class="btn-sm btn-outline" data-act="status">' + (closed ? "Reopen file" : "Close file") + "</button>" +
      (g.rec
        ? '<button type="button" class="btn-sm btn-outline" data-act="delete" title="Delete this file\'s description, status and planner (its drafts are kept)">🗑</button>'
        : "") +
      "</span></div>" +
      '<label class="fl-label" for="flDesc">Description</label>' +
      '<textarea id="flDesc" class="fl-desc-input" rows="2">' + esc(desc) + "</textarea>" +
      '<p class="rd-note" id="flSaved" role="status"></p>' +
      '<section class="fl-planner" aria-labelledby="flPlanTitle">' + plannerHtml(g) + "</section>" +
      '<section class="fl-planner fl-diary" id="flDiary" aria-labelledby="flRemTitle">' + diaryHtml(g) + "</section>" +
      '<h3 class="fl-h3">Drafts in this file <span>' + g.drafts.length + "</span></h3>" +
      (g.drafts.length
        ? '<ul class="rd-list">' + draftRows(g.drafts, true) + "</ul>"
        : '<p class="fl-hint">No drafts yet. A draft joins this file when its File No. is ' + esc(g.fileNo) +
          ", or start one with ✍ Draft in the planner.</p>");
    var ta = document.getElementById("flDesc");
    autoSize(ta);
    ta.addEventListener("input", function () {
      autoSize(ta);
      clearTimeout(saveTimer);
      saveTimer = setTimeout(saveDesc, 600);
    });
    ta.addEventListener("blur", flush);
    if (view.write) fillWriteChoices(g);
    if (view.rem) {
      var rt = document.getElementById("flRemText");
      if (rt && !rt.value) rt.focus();
    }
  }

  /* ── the planner ── */
  function plannerHtml(g) {
    var steps = stepsOf(g);
    var done = steps.filter(function (s) {
      return s.done;
    }).length;
    var head =
      '<div class="fl-plan-head"><h3 class="fl-h3" id="flPlanTitle">Planner' +
      (steps.length ? " <span>" + done + " of " + steps.length + " done</span>" : "") + "</h3>" +
      (steps.length
        ? '<button type="button" class="btn-sm btn-outline" data-act="edit">' + (view.editing ? "✓ Done editing" : "✎ Edit steps") + "</button>"
        : "") +
      "</div>";
    if (steps.length) {
      head +=
        '<div class="fl-bar" role="progressbar" aria-label="Steps done" aria-valuemin="0" aria-valuemax="' + steps.length +
        '" aria-valuenow="' + done + '"><span style="width:' + Math.round((done / steps.length) * 100) + '%"></span></div>';
    }
    if (!steps.length && !view.editing) {
      var po = planOptions();
      return (
        head +
        '<div class="fl-noplan">' +
        "<p>No steps yet. Choose a ready-made plan, or add your own steps.</p>" +
        '<div class="fl-addrow">' +
        (po
          ? '<select id="flPlanSel" aria-label="Plan">' + po + "</select>" +
            '<button type="button" class="btn-sm btn-sample" data-act="addplan">Use this plan</button>'
          : "") +
        '<button type="button" class="btn-sm btn-outline" data-act="edit">✎ Add your own steps</button>' +
        "</div>" +
        '<p class="fl-hint">Change the ready-made plans in Settings → File plans.</p>' +
        "</div>"
      );
    }
    return head + (view.editing ? editList(g, steps) : stepList(g, steps));
  }

  function stepList(g, steps) {
    var next = nextStep(steps);
    var linkable = g.drafts
      .slice()
      .sort(function (a, b) {
        return (b.updated || 0) - (a.updated || 0);
      });
    return (
      '<ol class="fl-steps">' +
      steps
        .map(function (s) {
          var state = s.done ? "done" : s === next ? "next" : "todo";
          var linked = draftIn(g, s.draftId);
          var meta = [];
          if (s.done) meta.push("done " + showDate(s.done));
          else if (state === "next") meta.push("<strong>Next</strong>");
          if (s.app) meta.push(APPS[s.app]);
          return (
            '<li class="fl-step fl-' + state + '">' +
            '<button type="button" class="fl-tick" data-act="tick" data-v="' + esc(s.id) + '" aria-pressed="' + !!s.done +
            '" title="' + (s.done ? "Done on " + showDate(s.done) + ". Click to undo." : "Mark as done today") + '">' +
            (s.done ? "✓" : "") + "</button>" +
            '<div class="fl-step-main">' +
            '<span class="fl-step-title">' + esc(s.title) + "</span>" +
            (meta.length ? '<small class="fl-step-meta">' + meta.join(" · ") + "</small>" : "") +
            (linked
              ? '<span class="fl-linked"><button type="button" class="fl-link" data-act="draft" data-v="' + esc(linked.id) +
                '" title="Open this draft: ' + esc(linked.title) + '">📄 ' + esc(dTitle(linked.title)) + "</button>" +
                '<button type="button" class="fl-unlink" data-act="unlink" data-v="' + esc(s.id) +
                '" title="Unlink the draft (the draft is kept)" aria-label="Unlink ' + esc(linked.title) + '">×</button></span>'
              : "") +
            "</div>" +
            '<div class="fl-step-acts">' +
            (!linked && linkable.length
              ? '<select class="fl-linksel" data-link="' + esc(s.id) + '" aria-label="Link a draft to ' + esc(s.title) + '">' +
                '<option value="">Link a draft…</option>' +
                linkable
                  .map(function (d) {
                    return '<option value="' + esc(d.id) + '">' + esc(dTitle(d.title)) + "</option>";
                  })
                  .join("") +
                "</select>"
              : "") +
            (!s.done
              ? '<button type="button" class="btn-sm btn-upload" data-act="write" data-v="' + esc(s.id) +
                '" aria-expanded="' + (view.write === s.id) + '" title="Start a new draft for this step, with the File No. filled in">✍ Draft</button>'
              : "") +
            "</div>" +
            (view.write === s.id ? '<div class="fl-write" id="flWrite"></div>' : "") +
            "</li>"
          );
        })
        .join("") +
      "</ol>"
    );
  }

  function appSelect(attr, value) {
    return (
      "<select " + attr + ' aria-label="Draft written in">' +
      '<option value="">No draft</option>' +
      Object.keys(APPS)
        .map(function (a) {
          return '<option value="' + a + '"' + (a === value ? " selected" : "") + ">" + APPS[a] + "</option>";
        })
        .join("") +
      "</select>"
    );
  }

  function editList(g, steps) {
    var po = planOptions();
    return (
      '<ol class="fl-steps fl-editing">' +
      steps
        .map(function (s, i) {
          return (
            '<li class="fl-step">' +
            '<input type="text" class="fl-step-input" data-title="' + esc(s.id) + '" value="' + esc(s.title) + '" aria-label="Step ' + (i + 1) + '" />' +
            appSelect('data-app="' + esc(s.id) + '"', s.app) +
            '<span class="fl-move">' +
            '<button type="button" class="fl-icon" data-act="up" data-v="' + esc(s.id) + '" title="Move up"' + (i ? "" : " disabled") + ">↑</button>" +
            '<button type="button" class="fl-icon" data-act="down" data-v="' + esc(s.id) + '" title="Move down"' + (i < steps.length - 1 ? "" : " disabled") + ">↓</button>" +
            '<button type="button" class="fl-icon" data-act="delstep" data-v="' + esc(s.id) + '" title="Remove this step">🗑</button>' +
            "</span></li>"
          );
        })
        .join("") +
      "</ol>" +
      '<form class="fl-addrow" id="flAddStep" autocomplete="off">' +
      '<input type="text" id="flNewStep" aria-label="New step" />' +
      appSelect('id="flNewStepApp"', "") +
      '<button type="submit" class="btn-sm btn-sample">+ Add step</button>' +
      "</form>" +
      (po
        ? '<div class="fl-addrow"><select id="flPlanSel" aria-label="Plan">' + po + "</select>" +
          '<button type="button" class="btn-sm btn-outline" data-act="addplan">Add the steps of this plan</button></div>'
        : "")
    );
  }

  // "✍ Draft": the app to write in (the step's own first), then a blank draft or a template
  function fillWriteChoices(g) {
    var box = document.getElementById("flWrite");
    if (!box) return;
    var step = null;
    stepsOf(g).forEach(function (s) {
      if (s.id === view.write) step = s;
    });
    if (!step) return;
    var tab = view.writeTab || step.app || "letter";
    var tabs = Object.keys(APPS);
    box.innerHTML =
      '<div class="fl-write-apps" role="group" aria-label="Write in">' +
      tabs
        .map(function (a) {
          return (
            '<button type="button" class="sc-chip" data-act="writetab" data-v="' + a + '" aria-pressed="' + (a === tab) + '">' +
            APPS[a] + "</button>"
          );
        })
        .join("") +
      "</div>" +
      '<div class="fl-write-list"><button type="button" class="fl-write-opt" data-act="writego" data-v="">📄 Blank ' +
      APPS[tab] + " draft</button><span class=\"fl-hint\">Loading templates…</span></div>";
    var D = window.OfficeDrafts;
    var list = D && D.tplList ? D.tplList(DRAFT_APP[tab]) : Promise.resolve([]);
    list.then(
      function (tpls) {
        if (view.write !== step.id || (view.writeTab || step.app || "letter") !== tab) return;
        var el = box.querySelector(".fl-write-list");
        el.innerHTML =
          '<button type="button" class="fl-write-opt" data-act="writego" data-v="">📄 Blank ' + APPS[tab] + " draft</button>" +
          tpls
            .map(function (t) {
              return '<button type="button" class="fl-write-opt" data-act="writego" data-v="' + esc(t.id) + '">📑 ' + esc(t.name) + "</button>";
            })
            .join("") +
          '<span class="fl-hint">The new draft opens in the ' + APPS[tab] + " tab with File No. " + esc(g.fileNo) +
          " and is linked to this step when it is first saved.</span>";
      },
      function () {
        var hint = box.querySelector(".fl-write-list .fl-hint");
        if (hint) hint.textContent = "";
      },
    );
  }

  function setSteps(g, steps) {
    g.rec = update(g.key, g.fileNo, { steps: steps });
  }

  function cloneSteps(g) {
    return stepsOf(g).map(function (s) {
      return Object.assign({}, s);
    });
  }

  function addPlanSteps(g) {
    var sel = document.getElementById("flPlanSel");
    var p = sel && plans()[+sel.value];
    if (!p) return;
    var steps = cloneSteps(g).concat(
      p.steps.map(function (s) {
        return { id: newId(), title: s.title, app: s.app, done: "" };
      }),
    );
    setSteps(g, steps);
  }

  /* ── the reminder diary ── */
  function diaryHtml(g) {
    var all = remindersOf(g);
    var open = all
      .filter(function (r) {
        return !r.closed;
      })
      .sort(byDue);
    var closed = all
      .filter(function (r) {
        return r.closed;
      })
      .sort(function (a, b) {
        return String(b.closed).localeCompare(String(a.closed));
      });
    var html =
      '<div class="fl-plan-head"><h3 class="fl-h3" id="flRemTitle">⏰ Reminder diary' +
      (open.length ? " <span>" + open.length + " waiting</span>" : "") + "</h3>" +
      (view.rem ? "" : '<button type="button" class="btn-sm btn-outline" data-act="remadd">+ Add reminder</button>') +
      "</div>";
    if (view.rem) html += remForm(g);
    html += open.length
      ? '<ul class="sc-list fl-rems">' + open.map(function (r) {
          return remRow(g, r);
        }).join("") + "</ul>"
      : view.rem
        ? ""
        : '<p class="fl-hint fl-rem-empty">No reminders. When a letter goes out and a reply is needed, add a reminder, ' +
          "or click <strong>📮 Despatched</strong> on the draft below.</p>";
    if (closed.length) {
      html +=
        '<button type="button" class="fl-back fl-rem-toggle" data-act="remclosed" aria-expanded="' + view.remClosed + '">' +
        (view.remClosed ? "Hide" : "Show") + " closed (" + closed.length + ")</button>";
      if (view.remClosed) {
        html += '<ul class="sc-list fl-rems">' + closed.map(function (r) {
          return remRow(g, r);
        }).join("") + "</ul>";
      }
    }
    return html;
  }

  function remRow(g, r) {
    var state = remState(r);
    var d = draftIn(g, r.draftId);
    var info = [];
    if (r.sent) info.push("Despatched " + showDate(r.sent));
    if (state === "closed") info.push("reply received " + showDate(r.closed));
    return (
      '<li class="sc-item is-' + (state === "later" ? "later" : state === "closed" ? "done" : state) + '">' +
      '<span class="sc-when">' + whenHtml(r) + "</span>" +
      '<span class="sc-info"><strong>' + esc(r.text) + "</strong>" +
      "<small>" + info.join(" · ") +
      (d
        ? (info.length ? " · " : "") + '<button type="button" class="fl-link" data-act="draft" data-v="' + esc(d.id) + '">📄 ' + esc(dTitle(d.title)) + "</button>"
        : "") +
      "</small></span>" +
      '<span class="sc-acts">' +
      (state === "closed"
        ? '<button type="button" class="btn-sm btn-outline" data-act="remreopen" data-v="' + esc(r.id) + '">Reopen</button>'
        : '<button type="button" class="btn-sm btn-sample" data-act="remreply" data-v="' + esc(r.id) + '" title="The reply came: close this reminder">✓ Reply received</button>' +
          '<button type="button" class="btn-sm btn-outline" data-act="remsnooze" data-v="' + esc(r.id) + '" title="Remind again 7 days from today">+7 days</button>' +
          '<button type="button" class="btn-sm btn-outline" data-act="remedit" data-v="' + esc(r.id) + '" title="Edit">✎</button>') +
      '<button type="button" class="btn-sm btn-outline" data-act="remdel" data-v="' + esc(r.id) + '" title="Delete" aria-label="Delete the reminder ' + esc(r.text) + '">🗑</button>' +
      "</span></li>"
    );
  }

  function autoRemText(d) {
    return d ? "Reply awaited: " + d.title : "";
  }

  function remForm(g) {
    var r = null;
    if (view.rem.id) {
      remindersOf(g).forEach(function (x) {
        if (x.id === view.rem.id) r = x;
      });
    }
    var draftId = r ? r.draftId || "" : view.rem.draftId || "";
    var sent = r ? r.sent || "" : today();
    var due = r ? r.due : addDays(today(), 15);
    var text = r ? r.text : autoRemText(draftIn(g, draftId));
    var drafts = g.drafts.slice().sort(function (a, b) {
      return (b.updated || 0) - (a.updated || 0);
    });
    return (
      '<form class="sc-form fl-form fl-remform" id="flRemForm" autocomplete="off">' +
      '<label for="flRemText">What to follow up</label>' +
      '<input type="text" id="flRemText" value="' + esc(text) + '" required />' +
      '<label for="flRemDraft">Draft</label>' +
      '<select id="flRemDraft"><option value="">None</option>' +
      drafts
        .map(function (d) {
          return '<option value="' + esc(d.id) + '"' + (d.id === draftId ? " selected" : "") + ">" + esc(dTitle(d.title)) + "</option>";
        })
        .join("") +
      "</select>" +
      '<div class="fl-remdates">' +
      '<label>Despatched on <input type="date" id="flRemSent" value="' + esc(sent) + '" /></label>' +
      '<label>Remind on <input type="date" id="flRemDue" value="' + esc(due) + '" required /></label>' +
      "</div>" +
      '<div class="fl-addrow fl-remdays" role="group" aria-label="Remind after"><span>Remind after</span>' +
      [7, 15, 30]
        .map(function (n) {
          return '<button type="button" class="sc-chip" data-act="remdays" data-v="' + n + '">' + n + " days</button>";
        })
        .join("") +
      "</div>" +
      '<div class="sc-form-actions">' +
      '<button type="submit" class="btn-sm btn-sample">' + (r ? "Save" : "Add reminder") + "</button>" +
      '<button type="button" class="btn-sm btn-outline" data-act="remcancel">Cancel</button>' +
      '<span class="rd-note error" id="flRemMsg" role="status"></span>' +
      "</div></form>"
    );
  }

  function setReminders(g, list) {
    g.rec = update(g.key, g.fileNo, { reminders: list });
  }

  function cloneReminders(g) {
    return remindersOf(g).map(function (r) {
      return Object.assign({}, r);
    });
  }

  function changeReminder(g, id, fn) {
    var list = cloneReminders(g);
    list.forEach(function (r) {
      if (r.id === id) fn(r);
    });
    setReminders(g, list);
  }

  /* ── Home tab: reminders due ── */
  function mountHome(el, o) {
    home = { el: el, openFile: (o && o.openFile) || null, onCount: (o && o.onCount) || null };
    el.addEventListener("click", function (e) {
      var b = e.target.closest("[data-hr]");
      if (!b) return;
      var act = b.getAttribute("data-hr");
      var key = b.getAttribute("data-k");
      var id = b.getAttribute("data-v");
      if (act === "open") {
        if (home.openFile) home.openFile(key);
      } else if (act === "reply" || act === "snooze") {
        try {
          var list = read();
          list.forEach(function (rec) {
            if (rec.key !== key) return;
            (rec.reminders || []).forEach(function (r) {
              if (r.id !== id) return;
              if (act === "reply") r.closed = today();
              else r.due = addDays(today(), 7);
            });
            rec.updated = Date.now();
          });
          write(list);
          homeNote(act === "reply" ? "✓ Closed: the reply was received." : "✓ Moved to " + showDate(addDays(today(), 7)) + ".", "ok");
        } catch (err) {
          homeNote("Could not save: the browser's storage is full or blocked.", "error");
        }
      } else if (act === "ics") {
        downloadIcs();
      }
    });
    renderHome();
  }

  function homeNote(text, kind) {
    var n = home && home.el.querySelector(".hr-note");
    if (!n) return;
    n.textContent = text;
    n.className = "rd-note hr-note" + (kind ? " " + kind : "");
  }

  function renderHome() {
    if (!home) return;
    var all = openReminders();
    var shown = all.filter(function (x) {
      var s = remState(x.r);
      return s !== "later";
    });
    var due = shown.filter(function (x) {
      var s = remState(x.r);
      return s === "overdue" || s === "today";
    }).length;
    if (home.onCount) home.onCount(due);
    var el = home.el;
    if (!all.length) {
      el.hidden = true;
      el.innerHTML = "";
      return;
    }
    el.hidden = false;
    var next = all[0];
    el.innerHTML =
      '<div class="sc-head"><h2 id="hrTitle">⏰ Reminders</h2>' +
      '<div class="sc-tools"><button type="button" class="btn-sm btn-outline" data-hr="ics" ' +
      'title="Download a calendar file (.ics) with the reminder dates, for Google Calendar or Outlook">📆 Calendar file</button></div></div>' +
      (shown.length
        ? '<ul class="sc-list">' +
          shown
            .map(function (x) {
              var r = x.r;
              var s = remState(r);
              var k = esc(x.rec.key);
              return (
                '<li class="sc-item is-' + s + '">' +
                '<span class="sc-when">' + whenHtml(r) + "</span>" +
                '<span class="sc-info"><strong>' + esc(r.text) + "</strong>" +
                "<small>" + esc(x.rec.fileNo) + (x.rec.description ? " · " + esc(x.rec.description) : "") +
                (r.sent ? " · despatched " + showDate(r.sent) : "") + "</small></span>" +
                '<span class="sc-acts">' +
                '<button type="button" class="btn-sm btn-sample" data-hr="reply" data-k="' + k + '" data-v="' + esc(r.id) + '">✓ Reply received</button>' +
                '<button type="button" class="btn-sm btn-outline" data-hr="snooze" data-k="' + k + '" data-v="' + esc(r.id) + '" title="Remind again 7 days from today">+7 days</button>' +
                '<button type="button" class="btn-sm btn-upload" data-hr="open" data-k="' + k + '">📁 Open file</button>' +
                "</span></li>"
              );
            })
            .join("") +
          "</ul>"
        : '<p class="sc-empty">No reminders due. Next: <strong>' + esc(next.r.text) + "</strong> on " + showDate(next.r.due) +
          " (" + esc(next.rec.fileNo) + ").</p>") +
      '<p class="rd-note hr-note" role="status"></p>';
  }

  function downloadIcs() {
    var S = window.OfficeSchedules;
    var all = openReminders();
    if (!all.length || !S || !S.fold) return;
    var stamp = new Date().toISOString().replace(/[-:]/g, "").replace(/\.\d+/, "");
    var L = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//e-Office Suite//Reminders//EN", "CALSCALE:GREGORIAN"];
    all.forEach(function (x) {
      var r = x.r;
      var title = r.text + " (" + x.rec.fileNo + ")";
      L.push(
        "BEGIN:VEVENT",
        "UID:" + r.id + "@e-office-suite-reminders",
        "DTSTAMP:" + stamp,
        "DTSTART;VALUE=DATE:" + r.due.replace(/-/g, ""),
        "DTEND;VALUE=DATE:" + addDays(r.due, 1).replace(/-/g, ""),
        "SUMMARY:" + S.icsText(title),
        "DESCRIPTION:" + S.icsText(
          "File " + x.rec.fileNo + (x.rec.description ? ": " + x.rec.description : "") +
            (r.sent ? ". Despatched " + showDate(r.sent) + "." : ""),
        ),
        "BEGIN:VALARM",
        "ACTION:DISPLAY",
        "DESCRIPTION:" + S.icsText(title),
        "TRIGGER:PT0S",
        "END:VALARM",
        "END:VEVENT",
      );
    });
    L.push("END:VCALENDAR");
    var blob = new Blob([L.map(S.fold).join("\r\n") + "\r\n"], { type: "text/calendar;charset=utf-8" });
    var url = URL.createObjectURL(blob);
    var a = document.createElement("a");
    a.href = url;
    a.download = "office_reminders.ics";
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    homeNote(
      "Downloaded office_reminders.ics with " + all.length + " reminder(s). Open it, or import it in Google Calendar or Outlook. " +
        "Download it again after you change the reminders.",
      "ok",
    );
  }

  /* ── description ── */
  function autoSize(ta) {
    ta.style.height = "auto";
    ta.style.height = Math.max(ta.scrollHeight + 2, 56) + "px";
  }

  function saveDesc() {
    saveTimer = null;
    var ta = document.getElementById("flDesc");
    var g = view.file && findGroup(view.file);
    if (!ta || !g) return;
    var text = ta.value.trim();
    if (text === ((g.rec && g.rec.description) || "")) return;
    try {
      g.rec = update(g.key, g.fileNo, { description: text });
      var n = document.getElementById("flSaved");
      if (n) {
        n.textContent = "✓ Saved";
        n.className = "rd-note ok";
      }
    } catch (e) {
      var m = document.getElementById("flSaved");
      if (m) {
        m.textContent = "Could not save the description: the browser's storage is full or blocked.";
        m.className = "rd-note error";
      }
    }
  }

  // save a description still waiting to be saved (leaving the tab or page)
  function flush() {
    if (saveTimer) {
      clearTimeout(saveTimer);
      saveDesc();
    }
  }

  // redraw the file page, keeping the scroll position
  function repaintFile() {
    var y = window.scrollY;
    paintFile();
    window.scrollTo(0, y);
  }

  function storageError() {
    var n = document.getElementById("flSaved");
    if (n) {
      n.textContent = "Could not save: the browser's storage is full or blocked.";
      n.className = "rd-note error";
    }
  }

  /* ── actions ── */
  function onClick(e) {
    var b = e.target.closest("[data-act]");
    if (!b || !root.contains(b) || b.tagName === "SELECT" || b.tagName === "FORM") return;
    var act = b.getAttribute("data-act");
    var v = b.getAttribute("data-v");
    var g = view.file && view.file !== NONE ? findGroup(view.file) : null;
    try {
      if (act === "filter") {
        view.filter = v;
        paintList();
      } else if (act === "section") {
        view.section = v;
        paintList();
      } else if (act === "new") {
        view.adding = !view.adding;
        paintList();
      } else if (act === "cancel") {
        view.adding = false;
        paintList();
      } else if (act === "open") {
        view.file = v;
        view.editing = false;
        view.write = null;
        view.rem = null;
        paint();
        root.scrollIntoView({ block: "start" });
      } else if (act === "back") {
        flush();
        view.file = null;
        view.editing = false;
        view.write = null;
        view.rem = null;
        load().then(paint);
      } else if (act === "draft") {
        flush();
        if (opts.openDraft) opts.openDraft(v);
      } else if (act === "note") {
        flush();
        if (opts.openNote) opts.openNote(v);
      } else if (act === "status") {
        flush();
        g.rec = update(g.key, g.fileNo, { status: statusOf(g) === "closed" ? "open" : "closed" });
        repaintFile();
      } else if (act === "delete") {
        if (
          !confirm(
            "Delete the description, status and planner of " + g.fileNo + "?\n\n" +
              (g.drafts.length
                ? "Its " + g.drafts.length + " draft(s) are kept, so the file stays in the list."
                : "It has no drafts, so it leaves the list."),
          )
        ) {
          return;
        }
        clearTimeout(saveTimer);
        saveTimer = null;
        removeRec(g.key);
        show(g.drafts.length ? g.key : null);
      } else if (act === "tick") {
        var steps = cloneSteps(g);
        steps.forEach(function (s) {
          if (s.id === v) s.done = s.done ? "" : today();
        });
        if (view.write === v) view.write = null;
        setSteps(g, steps);
        repaintFile();
      } else if (act === "unlink") {
        var st = cloneSteps(g);
        st.forEach(function (s) {
          if (s.id === v) s.draftId = "";
        });
        setSteps(g, st);
        repaintFile();
      } else if (act === "edit") {
        flushStepEdits(g);
        view.editing = !view.editing;
        view.write = null;
        repaintFile();
        if (view.editing && !stepsOf(g).length) {
          var ns = document.getElementById("flNewStep");
          if (ns) ns.focus();
        }
      } else if (act === "addplan") {
        flushStepEdits(g);
        addPlanSteps(g);
        repaintFile();
      } else if (act === "up" || act === "down") {
        flushStepEdits(g);
        var list = cloneSteps(g);
        for (var i = 0; i < list.length; i++) {
          if (list[i].id !== v) continue;
          var j = act === "up" ? i - 1 : i + 1;
          if (j < 0 || j >= list.length) break;
          var t = list[i];
          list[i] = list[j];
          list[j] = t;
          break;
        }
        setSteps(g, list);
        repaintFile();
      } else if (act === "delstep") {
        flushStepEdits(g);
        var gone = null;
        stepsOf(g).forEach(function (s) {
          if (s.id === v) gone = s;
        });
        if (gone && (gone.done || gone.draftId) && !confirm('Remove the step "' + gone.title + '"?')) return;
        setSteps(
          g,
          cloneSteps(g).filter(function (s) {
            return s.id !== v;
          }),
        );
        repaintFile();
      } else if (act === "write") {
        view.write = view.write === v ? null : v;
        view.writeTab = null;
        repaintFile();
      } else if (act === "writetab") {
        view.writeTab = v;
        fillWriteChoices(g);
      } else if (act === "remadd") {
        view.rem = {};
        repaintFile();
      } else if (act === "despatch") {
        view.rem = { draftId: v };
        repaintFile();
        var form = document.getElementById("flRemForm");
        if (form) form.scrollIntoView({ block: "center" });
      } else if (act === "remedit") {
        view.rem = { id: v };
        repaintFile();
      } else if (act === "remcancel") {
        view.rem = null;
        repaintFile();
      } else if (act === "remdays") {
        var sent = document.getElementById("flRemSent").value || today();
        document.getElementById("flRemDue").value = addDays(sent, +v);
      } else if (act === "remreply") {
        changeReminder(g, v, function (r) {
          r.closed = today();
        });
        repaintFile();
      } else if (act === "remreopen") {
        changeReminder(g, v, function (r) {
          r.closed = "";
        });
        repaintFile();
      } else if (act === "remsnooze") {
        changeReminder(g, v, function (r) {
          r.due = addDays(today(), 7);
        });
        repaintFile();
      } else if (act === "remdel") {
        var rm = null;
        remindersOf(g).forEach(function (r) {
          if (r.id === v) rm = r;
        });
        if (!rm || !confirm('Delete the reminder "' + rm.text + '"?')) return;
        if (view.rem && view.rem.id === v) view.rem = null;
        setReminders(
          g,
          cloneReminders(g).filter(function (r) {
            return r.id !== v;
          }),
        );
        repaintFile();
      } else if (act === "remclosed") {
        view.remClosed = !view.remClosed;
        repaintFile();
      } else if (act === "writego") {
        var tab = view.writeTab;
        if (!tab) {
          stepsOf(g).forEach(function (s) {
            if (s.id === view.write) tab = s.app;
          });
        }
        tab = tab || "letter";
        var stepId = view.write;
        view.write = null;
        flush();
        if (opts.newDraft) {
          opts.newDraft({ tab: tab, template: v || "", fileNo: g.fileNo, fileStep: g.key + "|" + stepId });
        }
        repaintFile();
      }
    } catch (err) {
      storageError();
    }
  }

  // a step's title typed in the edit list (saved on change, and before any other action)
  function flushStepEdits(g) {
    if (!g || !view.editing) return;
    var steps = cloneSteps(g);
    var changed = false;
    steps.forEach(function (s) {
      var inp = root.querySelector('[data-title="' + s.id + '"]');
      if (inp && inp.value.trim() && inp.value.trim() !== s.title) {
        s.title = inp.value.trim();
        changed = true;
      }
    });
    if (changed) setSteps(g, steps);
  }

  function onChange(e) {
    var t = e.target;
    var g = view.file && view.file !== NONE ? findGroup(view.file) : null;
    if (!g) return;
    try {
      if (t.id === "flRemDraft") {
        var txt = document.getElementById("flRemText");
        var auto = g.drafts.some(function (d) {
          return txt.value === autoRemText(d);
        });
        if (!txt.value.trim() || auto) txt.value = autoRemText(draftIn(g, t.value));
        return;
      }
      if (t.hasAttribute("data-link") && t.value) {
        var id = t.getAttribute("data-link");
        var steps = cloneSteps(g);
        steps.forEach(function (s) {
          if (s.id === id) s.draftId = t.value;
        });
        setSteps(g, steps);
        repaintFile();
      } else if (t.hasAttribute("data-app")) {
        var sid = t.getAttribute("data-app");
        var list = cloneSteps(g);
        list.forEach(function (s) {
          if (s.id === sid) s.app = t.value;
        });
        setSteps(g, list);
      } else if (t.hasAttribute("data-title")) {
        flushStepEdits(g);
      }
    } catch (err) {
      storageError();
    }
  }

  function onSubmit(e) {
    if (e.target.id === "flRemForm") {
      e.preventDefault();
      var rg = findGroup(view.file);
      var text = document.getElementById("flRemText").value.trim();
      var due = document.getElementById("flRemDue").value;
      var sentOn = document.getElementById("flRemSent").value;
      var dId = document.getElementById("flRemDraft").value;
      var rmsg = document.getElementById("flRemMsg");
      if (!rg || !text || !parseIso(due)) {
        rmsg.textContent = !text ? "Say what to follow up." : "Choose the date to remind on.";
        return;
      }
      try {
        if (view.rem && view.rem.id) {
          var editId = view.rem.id;
          changeReminder(rg, editId, function (r) {
            r.text = text;
            r.due = due;
            r.sent = sentOn;
            r.draftId = dId;
          });
        } else {
          setReminders(
            rg,
            cloneReminders(rg).concat([{ id: newId(), text: text, draftId: dId, sent: sentOn, due: due, closed: "" }]),
          );
        }
      } catch (err) {
        rmsg.textContent = "Could not save: the browser's storage is full or blocked.";
        return;
      }
      view.rem = null;
      repaintFile();
      return;
    }
    if (e.target.id === "flAddStep") {
      e.preventDefault();
      var g = findGroup(view.file);
      var title = document.getElementById("flNewStep").value.trim();
      if (!g || !title) return;
      try {
        flushStepEdits(g);
        setSteps(
          g,
          cloneSteps(g).concat([{ id: newId(), title: title, app: document.getElementById("flNewStepApp").value, done: "" }]),
        );
      } catch (err) {
        storageError();
        return;
      }
      repaintFile();
      var ns = document.getElementById("flNewStep");
      if (ns) ns.focus();
      return;
    }
    if (e.target.id !== "flNewForm") return;
    e.preventDefault();
    var raw = document.getElementById("flNewNo").value.trim();
    var desc = document.getElementById("flNewDesc").value.trim();
    var planSel = document.getElementById("flNewPlan");
    var msg = document.getElementById("flNewMsg");
    var key = normalize(raw);
    if (!key) {
      msg.textContent = "Type the file number.";
      return;
    }
    var have = findGroup(key);
    if (have && have.rec) {
      msg.textContent = "";
      view.adding = false;
      view.file = key;
      paint();
      return;
    }
    if (!isEofficeFormat(raw) && msg.getAttribute("data-asked") !== key) {
      msg.textContent = "This is not in the eOffice format (GCUDM/100/2026-A1). Click Create file again to keep it as typed.";
      msg.setAttribute("data-asked", key);
      return;
    }
    var changes = { description: desc };
    var p = planSel && planSel.value !== "" ? plans()[+planSel.value] : null;
    if (p) {
      changes.steps = p.steps.map(function (s) {
        return { id: newId(), title: s.title, app: s.app, done: "" };
      });
    }
    try {
      update(key, isEofficeFormat(raw) ? key : raw, changes);
    } catch (err) {
      msg.textContent = "Could not save: the browser's storage is full or blocked.";
      return;
    }
    view.adding = false;
    view.filter = "open";
    show(key);
  }

  /* ── Settings → File plans ── */
  function renderPlansEditor(el) {
    el.innerHTML =
      '<p class="pf-note">The ready-made plans offered in a file\'s planner. A line starting with <strong>#</strong> ' +
      "begins a plan (for example <code># Purchase of equipment</code>); then one step per line. " +
      "End a step with <code>| Letter</code>, <code>| Proceedings</code>, <code>| Circular</code> or <code>| RTI</code> " +
      "to say where its draft is written. Changing a plan does not change files that already use it.</p>" +
      '<textarea class="nw-text" rows="18" spellcheck="false" aria-label="File plans"></textarea>' +
      '<div class="backup-actions">' +
      '<button type="button" class="btn-sm btn-sample" data-fp="save">Save plans</button>' +
      '<button type="button" class="btn-sm btn-outline" data-fp="reset">Use the starter plans</button>' +
      "</div>" +
      '<p class="rd-note fp-status" role="status"></p>';
    var ta = el.querySelector(".nw-text");
    var st = el.querySelector(".fp-status");
    ta.value = plansText();
    el.onclick = function (e) {
      var b = e.target.closest("[data-fp]");
      if (!b) return;
      if (b.getAttribute("data-fp") === "save") {
        try {
          localStorage.setItem(PLANS_KEY, ta.value.replace(/\r\n/g, "\n").trim());
        } catch (ex) {
          st.textContent = "Could not save. " + ex.message;
          st.className = "rd-note fp-status error";
          return;
        }
        st.textContent = "✓ Saved. " + plans().length + " plan(s).";
        st.className = "rd-note fp-status ok";
      } else {
        if (!confirm("Replace your file plans with the starter plans?")) return;
        localStorage.removeItem(PLANS_KEY);
        ta.value = STARTER_PLANS;
        st.textContent = "✓ The starter plans are back.";
        st.className = "rd-note fp-status ok";
      }
    };
  }

  function mount(el, o) {
    root = el;
    opts = o || {};
    root.addEventListener("click", onClick);
    root.addEventListener("change", onChange);
    root.addEventListener("submit", onSubmit);
    window.addEventListener("pagehide", flush);
    document.addEventListener("officefiles:changed", function () {
      renderHome();
      if (root && !root.closest("[hidden]")) show();
    });
    // a draft started from a step was linked in another tab's app
    window.addEventListener("storage", function (e) {
      if (e.key !== KEY) return;
      renderHome();
      if (root && !root.closest("[hidden]")) show();
    });
  }

  return {
    mount: mount,
    show: show,
    flush: flush,
    normalize: normalize,
    sectionOf: sectionOf,
    fileNoOfDraft: fileNoOfDraft,
    plans: plans,
    renderPlansEditor: renderPlansEditor,
    mountHome: mountHome,
    renderHome: renderHome,
    KEY: KEY,
    PLANS_KEY: PLANS_KEY,
  };
})();
