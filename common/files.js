/* e-Office Suite 2.1 - Files (the Files tab of index.html).

   Every draft has a file number (File No.: Letter, RTI and Circular keep it
   as data.refNumber, Proceedings as data.orderNumber). The Files tab groups
   the drafts by that number, so one eOffice file shows all its drafts, and
   keeps a description and an Open / Closed status for each file.

   Matching ignores spaces, capitals and leading zeros, and uses only the
   file-number part of the field: "gcudm / 0100 / 2026 - a1 (2)" belongs to
   GCUDM/100/2026-A1. A number in another format is grouped by its exact
   text (in capitals).

   Kept in this browser, apart from the drafts:
     localStorage "os21_files"  [{ key, fileNo, description, status,
                                   created, updated }]
   A file has a record only once it is given a description, created with
   "+ New file" or closed; a file that only has drafts needs none. Deleting
   a draft never deletes a file. The drafts backup file carries the records
   (common/drafts.js).

   index.html: OfficeFiles.mount(el, { openDraft(id), openNote(id) }),
               OfficeFiles.show(key?)
*/
var OfficeFiles = (function () {
  "use strict";

  var KEY = "os21_files";
  var NONE = "__none__"; // the page of drafts without a file number
  var FORMAT = /([A-Za-z][A-Za-z.]*)\s*\/\s*(\d+)\s*\/\s*(\d{4})\s*-\s*([A-Za-z]+\s*\d*)/;

  var root = null;
  var opts = {};
  var view = { file: null, filter: "open", section: "all", q: "", adding: false };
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
  }

  function getRec(key) {
    var list = read();
    for (var i = 0; i < list.length; i++) if (list[i].key === key) return list[i];
    return null;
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

  function findGroup(key) {
    for (var i = 0; i < groups.length; i++) if (groups[i].key === key) return groups[i];
    return null;
  }

  /* ── drawing ── */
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

  function show(key) {
    flush();
    if (key !== undefined) {
      view.file = key || null;
      view.adding = false;
    }
    load().then(paint);
  }

  function paint() {
    if (!root) return;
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
      '<p class="fl-hint">Drafts are grouped by their <strong>File No.</strong> Search by file number, description or draft title.</p>' +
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
      shown
        .map(function (g) {
          var desc = g.rec && g.rec.description;
          var closed = statusOf(g) === "closed";
          return (
            '<li><button type="button" class="fl-row' + (closed ? " fl-closed" : "") + '" data-act="open" data-v="' + esc(g.key) + '">' +
            '<span class="fl-no">' + esc(g.fileNo) + "</span>" +
            '<span class="fl-desc' + (desc ? "" : " fl-muted") + '">' + esc(desc || "No description yet") + "</span>" +
            '<span class="fl-meta">' + g.drafts.length + " draft" + (g.drafts.length === 1 ? "" : "s") +
            (g.last ? " · " + esc(when(g.last)) : "") + (closed ? " · Closed" : "") + "</span>" +
            "</button></li>"
          );
        })
        .join("") +
      (noNumber.length && view.filter !== "closed" && view.section === "all" && !words.length
        ? '<li><button type="button" class="fl-row fl-none" data-act="open" data-v="' + NONE + '">' +
          '<span class="fl-no">No file number</span>' +
          '<span class="fl-desc fl-muted">Drafts with an empty File No.</span>' +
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

  function newForm() {
    return (
      '<form class="sc-form fl-form" id="flNewForm" autocomplete="off">' +
      '<label for="flNewNo">File No. <small>(as in eOffice, for example GCUDM/100/2026-A1)</small></label>' +
      '<input type="text" id="flNewNo" required />' +
      '<label for="flNewDesc">Description</label>' +
      '<textarea id="flNewDesc" rows="2"></textarea>' +
      '<div class="sc-form-actions">' +
      '<button type="submit" class="btn-sm btn-sample">Create file</button>' +
      '<button type="button" class="btn-sm btn-outline" data-act="cancel">Cancel</button>' +
      '<span class="rd-note error" id="flNewMsg" role="status"></span>' +
      "</div></form>"
    );
  }

  function draftRows(list) {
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
          '<span class="rd-info"><strong>' + esc(d.title) + "</strong>" +
          "<small>" + esc(apps[d.app] || d.app) + " · " + esc(when(d.updated)) +
          (hasNote ? " · 📝 has a note" : "") + "</small></span>" +
          '<button type="button" class="btn-sm btn-upload" data-act="draft" data-v="' + esc(d.id) + '">Open</button>' +
          '<button type="button" class="btn-sm btn-outline" data-act="note" data-v="' + esc(d.id) + '">📝 Note</button>' +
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
        ? '<button type="button" class="btn-sm btn-outline" data-act="delete" title="Delete this file\'s description and status (its drafts are kept)">🗑</button>'
        : "") +
      "</span></div>" +
      '<label class="fl-label" for="flDesc">Description</label>' +
      '<textarea id="flDesc" class="fl-desc-input" rows="2">' + esc(desc) + "</textarea>" +
      '<p class="rd-note" id="flSaved" role="status"></p>' +
      '<h3 class="fl-h3">Drafts in this file <span>' + g.drafts.length + "</span></h3>" +
      (g.drafts.length
        ? '<ul class="rd-list">' + draftRows(g.drafts) + "</ul>"
        : '<p class="fl-hint">No drafts yet. A draft joins this file when its File No. is ' + esc(g.fileNo) + ".</p>");
    var ta = document.getElementById("flDesc");
    autoSize(ta);
    ta.addEventListener("input", function () {
      autoSize(ta);
      clearTimeout(saveTimer);
      saveTimer = setTimeout(saveDesc, 600);
    });
    ta.addEventListener("blur", flush);
  }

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

  /* ── actions ── */
  function onClick(e) {
    var b = e.target.closest("[data-act]");
    if (!b || !root.contains(b)) return;
    var act = b.getAttribute("data-act");
    var v = b.getAttribute("data-v");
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
      paint();
      root.scrollIntoView({ block: "start" });
    } else if (act === "back") {
      flush();
      view.file = null;
      load().then(paint);
    } else if (act === "draft") {
      flush();
      if (opts.openDraft) opts.openDraft(v);
    } else if (act === "note") {
      flush();
      if (opts.openNote) opts.openNote(v);
    } else if (act === "status") {
      flush();
      var g = findGroup(view.file);
      g.rec = update(g.key, g.fileNo, { status: statusOf(g) === "closed" ? "open" : "closed" });
      paintFile();
    } else if (act === "delete") {
      var f = findGroup(view.file);
      if (
        !confirm(
          "Delete the description and status of " + f.fileNo + "?\n\n" +
            (f.drafts.length
              ? "Its " + f.drafts.length + " draft(s) are kept, so the file stays in the list."
              : "It has no drafts, so it leaves the list."),
        )
      ) {
        return;
      }
      clearTimeout(saveTimer);
      saveTimer = null;
      removeRec(f.key);
      show(f.drafts.length ? f.key : null);
    }
  }

  function onSubmit(e) {
    if (e.target.id !== "flNewForm") return;
    e.preventDefault();
    var raw = document.getElementById("flNewNo").value.trim();
    var desc = document.getElementById("flNewDesc").value.trim();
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
    try {
      update(key, isEofficeFormat(raw) ? key : raw, { description: desc });
    } catch (err) {
      msg.textContent = "Could not save: the browser's storage is full or blocked.";
      return;
    }
    view.adding = false;
    view.filter = "open";
    show(key);
  }

  function mount(el, o) {
    root = el;
    opts = o || {};
    root.addEventListener("click", onClick);
    root.addEventListener("submit", onSubmit);
    window.addEventListener("pagehide", flush);
    document.addEventListener("officefiles:changed", function () {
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
    KEY: KEY,
  };
})();
