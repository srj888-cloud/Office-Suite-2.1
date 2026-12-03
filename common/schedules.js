/* e-Office Suite 2.1 - Schedules on the Home tab.

   Office work that comes round again (Annual Stock Verification, Professional
   Tax, Income Tax returns, Non-Plan allotment...) and one-time work, each
   with its next due date. "Done" moves recurring work on to its next date.

   Kept in this browser: localStorage "os21_schedules", a list of
     { id, title, freq, due: "YYYY-MM-DD", day, remind, template, note,
       done, lastDone, created, updated }
   freq: yearly | halfyearly | quarterly | monthly | weekly | once
   day:  the day of the month to keep (31 stays 31 after a short month)
   The drafts backup file carries the list too (common/drafts.js).

   index.html: OfficeSchedules.mount(element, { openTemplate(t), onCount(n) })
*/
var OfficeSchedules = (function () {
  "use strict";

  var KEY = "os21_schedules";
  var FREQS = [
    ["yearly", "Yearly", 12],
    ["halfyearly", "Half-yearly", 6],
    ["quarterly", "Quarterly", 3],
    ["monthly", "Monthly", 1],
    ["weekly", "Weekly", 0],
    ["once", "One-time", 0],
  ];
  var FREQ = {};
  FREQS.forEach(function (f) {
    FREQ[f[0]] = { label: f[1], months: f[2] };
  });
  // days before the due date that it starts showing as "due soon"
  var REMIND = { yearly: 30, halfyearly: 15, quarterly: 15, monthly: 5, weekly: 1, once: 7 };
  var SUGGESTED = [
    { title: "Annual Stock Verification", freq: "yearly" },
    { title: "Constitution of various committees", freq: "yearly" },
    { title: "Professional Tax", freq: "halfyearly" },
    { title: "Income Tax filing", freq: "quarterly" },
    { title: "Non-Plan allotment", freq: "monthly" },
  ];
  var APP_LABELS = { letter: "Letter", proceedings: "Proceedings", notice: "Circular" };

  /* ── storage ── */
  function valid(s) {
    return s && s.id && s.title && FREQ[s.freq] && /^\d{4}-\d{2}-\d{2}$/.test(s.due);
  }

  function load() {
    try {
      var l = JSON.parse(localStorage.getItem(KEY) || "[]");
      return Array.isArray(l) ? l.filter(valid) : [];
    } catch (e) {
      return [];
    }
  }

  function save(list) {
    localStorage.setItem(KEY, JSON.stringify(list));
    document.dispatchEvent(new CustomEvent("officeschedules:changed"));
  }

  function newId() {
    return "s" + Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
  }

  /* ── dates ("YYYY-MM-DD", local time) ── */
  function pad(n) {
    return (n < 10 ? "0" : "") + n;
  }
  function iso(d) {
    return d.getFullYear() + "-" + pad(d.getMonth() + 1) + "-" + pad(d.getDate());
  }
  function parse(s) {
    var p = s.split("-");
    return new Date(+p[0], +p[1] - 1, +p[2]);
  }
  function today() {
    return iso(new Date());
  }
  function daysBetween(a, b) {
    return Math.round((parse(b) - parse(a)) / 86400000);
  }
  function showDate(s) {
    if (!s) return "";
    var p = s.split("-");
    return p[2] + "-" + p[1] + "-" + p[0];
  }

  // The date one period after s.due, keeping the day of the month
  // (31 becomes 30 or 28 in a short month, and 31 again after it).
  function nextDue(s) {
    var d = parse(s.due);
    if (s.freq === "weekly") {
      d.setDate(d.getDate() + 7);
      return iso(d);
    }
    var months = FREQ[s.freq].months;
    if (!months) return s.due;
    var day = s.day || d.getDate();
    var m = d.getMonth() + months;
    var y = d.getFullYear() + Math.floor(m / 12);
    m = m % 12;
    var last = new Date(y, m + 1, 0).getDate();
    return iso(new Date(y, m, Math.min(day, last)));
  }

  // overdue | today | soon | later | done, and days until due
  function status(s, t) {
    if (s.done) return { kind: "done", days: 0 };
    var days = daysBetween(t || today(), s.due);
    var remind = s.remind == null ? REMIND[s.freq] : s.remind;
    return {
      kind: days < 0 ? "overdue" : days === 0 ? "today" : days <= remind ? "soon" : "later",
      days: days,
    };
  }

  // how many need attention now (overdue, today or within the reminder days)
  function dueCount() {
    var t = today();
    return load().filter(function (s) {
      var k = status(s, t).kind;
      return k === "overdue" || k === "today" || k === "soon";
    }).length;
  }

  function esc(s) {
    return String(s == null ? "" : s)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  /* ── the Home tab section ── */
  var root = null;
  var opts = {};
  var filter = "all";
  var showDone = false;
  var editingId = null; // id, "new", or null
  var undo = null; // copy of the item before the last Done
  var templates = [];

  function $(sel) {
    return root.querySelector(sel);
  }

  function mount(el, options) {
    root = el;
    opts = options || {};
    root.innerHTML =
      '<div class="sc-head">' +
      '<h2 id="scTitle">📅 Schedules</h2>' +
      '<div class="sc-tools">' +
      '<button type="button" class="btn-sm btn-sample" data-act="add">+ Add</button>' +
      '<button type="button" class="btn-sm btn-outline" data-act="ics" title="Download a calendar file (.ics) to add these dates, with reminders, to Google Calendar or Outlook">📆 Calendar file</button>' +
      "</div></div>" +
      '<div class="sc-filters" role="group" aria-label="Show"></div>' +
      '<form class="sc-form" hidden novalidate>' +
      '<div class="sc-grid">' +
      '<label class="sc-wide">Work<input name="title" list="scSuggest" maxlength="120" autocomplete="off" placeholder="e.g. Annual Stock Verification" /></label>' +
      '<datalist id="scSuggest">' +
      SUGGESTED.map(function (s) {
        return '<option value="' + esc(s.title) + '"></option>';
      }).join("") +
      "</datalist>" +
      '<label>Repeats<select name="freq">' +
      FREQS.map(function (f) {
        return '<option value="' + f[0] + '">' + f[1] + "</option>";
      }).join("") +
      "</select></label>" +
      '<label>Next due date<input type="date" name="due" /></label>' +
      '<label>Remind (days before)<input type="number" name="remind" min="0" max="365" /></label>' +
      '<label class="sc-wide">Template for the draft (optional)<select name="template"></select></label>' +
      '<label class="sc-wide">Note (optional)<input name="note" maxlength="300" placeholder="e.g. Report to the Directorate by the 10th" /></label>' +
      "</div>" +
      '<p class="rd-note error sc-err" role="alert" hidden></p>' +
      '<div class="sc-form-actions">' +
      '<button type="submit" class="btn-sm btn-sample">Save</button>' +
      '<button type="button" class="btn-sm btn-outline" data-act="cancel">Cancel</button>' +
      "</div></form>" +
      '<ul class="sc-list"></ul>' +
      '<p class="rd-note sc-note" role="status"></p>';

    root.addEventListener("click", onClick);
    var form = $(".sc-form");
    form.addEventListener("submit", onSubmit);
    form.freq.addEventListener("change", function () {
      if (form.remind.getAttribute("data-auto") === "1") form.remind.value = REMIND[form.freq.value];
    });
    form.remind.addEventListener("input", function () {
      form.remind.setAttribute("data-auto", "0");
    });
    form.title.addEventListener("change", function () {
      if (editingId !== "new") return;
      SUGGESTED.forEach(function (s) {
        if (s.title === form.title.value) {
          form.freq.value = s.freq;
          form.freq.dispatchEvent(new Event("change"));
        }
      });
    });

    document.addEventListener("officeschedules:changed", render);
    document.addEventListener("officetemplates:changed", loadTemplates);
    document.addEventListener("officedrafts:ready", loadTemplates);
    window.addEventListener("storage", function (e) {
      if (e.key === KEY) render();
    });
    // the day changes while the page stays open
    document.addEventListener("visibilitychange", function () {
      if (!document.hidden) render();
    });
    setInterval(render, 30 * 60 * 1000);
    loadTemplates();
    render();
  }

  function loadTemplates() {
    if (!window.OfficeDrafts || !OfficeDrafts.tplList) return;
    OfficeDrafts.tplList().then(
      function (list) {
        templates = list || [];
        render();
      },
      function () {},
    );
  }

  function templateOf(s) {
    if (!s.template) return null;
    for (var i = 0; i < templates.length; i++) {
      if (templates[i].id === s.template) return templates[i];
    }
    return null;
  }

  function whenText(st, s) {
    var d = st.days;
    if (st.kind === "done") return "<strong>Done</strong><small>" + showDate(s.lastDone) + "</small>";
    if (st.kind === "overdue") {
      return "<strong>Overdue " + -d + (d === -1 ? " day" : " days") + "</strong><small>" + showDate(s.due) + "</small>";
    }
    if (st.kind === "today") return "<strong>Due today</strong><small>" + showDate(s.due) + "</small>";
    return (
      "<strong>" + showDate(s.due) + "</strong><small>in " + d + (d === 1 ? " day" : " days") + "</small>"
    );
  }

  function render() {
    if (!root) return;
    var t = today();
    var all = load();
    var active = all.filter(function (s) {
      return !s.done;
    });
    var doneList = all.filter(function (s) {
      return s.done;
    });

    // filter chips: All + each kind that has work in it
    var counts = {};
    active.forEach(function (s) {
      counts[s.freq] = (counts[s.freq] || 0) + 1;
    });
    if (filter !== "all" && !counts[filter]) filter = "all";
    var chips = [["all", "All", active.length]].concat(
      FREQS.filter(function (f) {
        return counts[f[0]];
      }).map(function (f) {
        return [f[0], f[1], counts[f[0]]];
      }),
    );
    $(".sc-filters").innerHTML =
      active.length || doneList.length
        ? chips
            .map(function (c) {
              return (
                '<button type="button" class="sc-chip" data-act="filter" data-f="' + c[0] + '" aria-pressed="' +
                (filter === c[0]) + '">' + c[1] + " <span>" + c[2] + "</span></button>"
              );
            })
            .join("") +
          (doneList.length
            ? '<button type="button" class="sc-chip sc-chip-done" data-act="toggleDone" aria-pressed="' + showDone +
              '">Completed <span>' + doneList.length + "</span></button>"
            : "")
        : "";

    var list = active
      .filter(function (s) {
        return filter === "all" || s.freq === filter;
      })
      .sort(function (a, b) {
        return a.due < b.due ? -1 : a.due > b.due ? 1 : String(a.title).localeCompare(String(b.title));
      });
    if (showDone && filter === "all") {
      list = list.concat(
        doneList.sort(function (a, b) {
          return (b.lastDone || "") < (a.lastDone || "") ? -1 : 1;
        }),
      );
    }

    var ul = $(".sc-list");
    if (!all.length) {
      ul.innerHTML =
        '<li class="sc-empty">No schedules yet. Add the work your office does every year, half-year, quarter, month or week, ' +
        "and it shows here when it is due. To start with:" +
        '<span class="sc-suggest">' +
        SUGGESTED.map(function (s, i) {
          return (
            '<button type="button" class="sc-chip" data-act="suggest" data-i="' + i + '">' + esc(s.title) +
            " <span>" + FREQ[s.freq].label + "</span></button>"
          );
        }).join("") +
        "</span></li>";
    } else if (!list.length) {
      ul.innerHTML = '<li class="sc-empty">Nothing to do here. All one-time work is completed.</li>';
    } else {
      ul.innerHTML = list
        .map(function (s) {
          var st = status(s, t);
          var tpl = templateOf(s);
          var info = ['<span class="sc-freq">' + FREQ[s.freq].label + "</span>"];
          if (s.lastDone && !s.done) info.push("Last done " + showDate(s.lastDone));
          if (tpl) info.push("Template: " + esc(tpl.name));
          if (s.note) info.push(esc(s.note));
          var id = esc(s.id);
          return (
            '<li class="sc-item is-' + st.kind + '">' +
            '<span class="sc-when">' + whenText(st, s) + "</span>" +
            '<span class="sc-info"><strong>' + esc(s.title) + "</strong><small>" + info.join(" · ") + "</small></span>" +
            '<span class="sc-acts">' +
            (s.done
              ? '<button type="button" class="btn-sm btn-outline" data-act="reopen" data-id="' + id + '">Reopen</button>'
              : '<button type="button" class="btn-sm btn-sample" data-act="done" data-id="' + id + '" title="' +
                (s.freq === "once" ? "Mark as done" : "Done for this time: moves to " + showDate(nextDue(s))) +
                '">✓ Done</button>') +
            (tpl && !s.done
              ? '<button type="button" class="btn-sm btn-upload" data-act="draft" data-id="' + id +
                '" title="Start a new draft from the template">✍ Draft</button>'
              : "") +
            '<button type="button" class="btn-sm btn-outline" data-act="edit" data-id="' + id + '">Edit</button>' +
            '<button type="button" class="btn-sm btn-outline sc-del" data-act="del" data-id="' + id +
            '" aria-label="Delete ' + esc(s.title) + '" title="Delete">🗑</button>' +
            "</span></li>"
          );
        })
        .join("");
    }
    if (opts.onCount) opts.onCount(dueCount());
  }

  function note(html, kind) {
    var el = $(".sc-note");
    el.innerHTML = html || "";
    el.className = "rd-note sc-note" + (kind ? " " + kind : "");
  }

  function find(list, id) {
    for (var i = 0; i < list.length; i++) if (list[i].id === id) return i;
    return -1;
  }

  function onClick(e) {
    var b = e.target.closest("[data-act]");
    if (!b || !root.contains(b)) return;
    var act = b.getAttribute("data-act");
    var id = b.getAttribute("data-id");
    var list, i, s;
    if (act === "add") return openForm(null);
    if (act === "suggest") return openForm(null, SUGGESTED[+b.getAttribute("data-i")]);
    if (act === "cancel") return closeForm();
    if (act === "ics") return downloadIcs();
    if (act === "filter") {
      filter = b.getAttribute("data-f");
      return render();
    }
    if (act === "toggleDone") {
      showDone = !showDone;
      return render();
    }
    if (act === "undo") {
      if (!undo) return;
      list = load();
      i = find(list, undo.id);
      if (i !== -1) list[i] = undo;
      undo = null;
      save(list);
      return note("Undone.", "ok");
    }
    list = load();
    i = find(list, id);
    if (i === -1) return;
    s = list[i];
    if (act === "edit") return openForm(s);
    if (act === "draft") {
      var tpl = templateOf(s);
      if (tpl && opts.openTemplate) opts.openTemplate(tpl);
      return;
    }
    if (act === "del") {
      if (!confirm('Delete the schedule "' + s.title + '"?')) return;
      list.splice(i, 1);
      save(list);
      if (editingId === id) closeForm();
      return note("Deleted " + esc(s.title) + ".", "ok");
    }
    if (act === "done") {
      undo = JSON.parse(JSON.stringify(s));
      s.lastDone = today();
      s.updated = Date.now();
      if (s.freq === "once") s.done = true;
      else s.due = nextDue(s);
      save(list);
      return note(
        "✓ " + esc(s.title) + (s.done ? " is done." : ": next due " + showDate(s.due) + ".") +
          ' <button type="button" class="sc-link" data-act="undo">Undo</button>',
        "ok",
      );
    }
    if (act === "reopen") {
      s.done = false;
      s.updated = Date.now();
      save(list);
      return note(esc(s.title) + " is open again.", "ok");
    }
  }

  function fillTemplateSelect(sel, value) {
    var groups = {};
    templates.forEach(function (t) {
      (groups[t.app] = groups[t.app] || []).push(t);
    });
    sel.innerHTML =
      '<option value="">None</option>' +
      Object.keys(APP_LABELS)
        .filter(function (a) {
          return groups[a];
        })
        .map(function (a) {
          return (
            '<optgroup label="' + APP_LABELS[a] + '">' +
            groups[a].map(function (t) {
              return '<option value="' + esc(t.id) + '">' + esc(t.name) + "</option>";
            }).join("") +
            "</optgroup>"
          );
        })
        .join("");
    sel.value = value || "";
  }

  function openForm(s, preset) {
    var form = $(".sc-form");
    editingId = s ? s.id : "new";
    var v = s || preset || {};
    form.title.value = v.title || "";
    form.freq.value = v.freq || "yearly";
    form.due.value = s ? s.due : "";
    form.remind.value = s && s.remind != null ? s.remind : REMIND[form.freq.value];
    form.remind.setAttribute("data-auto", s ? "0" : "1");
    form.note.value = (s && s.note) || "";
    fillTemplateSelect(form.template, s && s.template);
    $(".sc-err").hidden = true;
    form.hidden = false;
    note("");
    (preset && !s ? form.due : form.title).focus();
  }

  function closeForm() {
    editingId = null;
    $(".sc-form").hidden = true;
  }

  function onSubmit(e) {
    e.preventDefault();
    var form = $(".sc-form");
    var err = $(".sc-err");
    var title = form.title.value.trim();
    var due = form.due.value;
    var remind = parseInt(form.remind.value, 10);
    var problem = !title
      ? "Type the work, e.g. Annual Stock Verification."
      : !/^\d{4}-\d{2}-\d{2}$/.test(due)
        ? "Choose the next due date."
        : null;
    if (problem) {
      err.textContent = problem;
      err.hidden = false;
      (title ? form.due : form.title).focus();
      return;
    }
    var list = load();
    var i = editingId === "new" ? -1 : find(list, editingId);
    var s = i === -1 ? { id: newId(), created: Date.now(), done: false } : list[i];
    if (s.due !== due) s.day = parse(due).getDate();
    s.title = title;
    s.freq = form.freq.value;
    s.due = due;
    s.remind = isNaN(remind) || remind < 0 ? REMIND[s.freq] : Math.min(remind, 365);
    s.template = form.template.value || "";
    s.note = form.note.value.trim();
    s.updated = Date.now();
    if (i === -1) list.push(s);
    try {
      save(list);
    } catch (ex) {
      err.textContent = "Could not save in this browser. " + ex.message;
      err.hidden = false;
      return;
    }
    closeForm();
    note("Saved " + esc(title) + ". Next due " + showDate(due) + ".", "ok");
  }

  /* ── calendar file (.ics) for Google Calendar / Outlook ── */
  function icsText(s) {
    return String(s).replace(/\\/g, "\\\\").replace(/;/g, "\\;").replace(/,/g, "\\,").replace(/\r?\n/g, "\\n");
  }

  // lines longer than 75 bytes are folded (UTF-8: Malayalam letters are 3 bytes)
  function fold(line) {
    var out = [];
    var cur = "";
    var bytes = 0;
    for (var i = 0; i < line.length; i++) {
      var ch = line[i];
      var code = line.charCodeAt(i);
      if (code >= 0xd800 && code <= 0xdbff) ch += line[++i];
      var n = unescape(encodeURIComponent(ch)).length;
      if (bytes + n > (out.length ? 74 : 75)) {
        out.push(cur);
        cur = "";
        bytes = 0;
      }
      cur += ch;
      bytes += n;
    }
    out.push(cur);
    return out.join("\r\n ");
  }

  var RRULE = {
    yearly: "FREQ=YEARLY",
    halfyearly: "FREQ=MONTHLY;INTERVAL=6",
    quarterly: "FREQ=MONTHLY;INTERVAL=3",
    monthly: "FREQ=MONTHLY",
    weekly: "FREQ=WEEKLY",
  };

  function downloadIcs() {
    var list = load().filter(function (s) {
      return !s.done;
    });
    if (!list.length) {
      note("Add a schedule first.", "error");
      return;
    }
    var stamp = new Date().toISOString().replace(/[-:]/g, "").replace(/\.\d+/, "");
    var L = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//e-Office Suite//Schedules//EN", "CALSCALE:GREGORIAN"];
    list.forEach(function (s) {
      var end = parse(s.due);
      end.setDate(end.getDate() + 1);
      var remind = s.remind == null ? REMIND[s.freq] : s.remind;
      var rule = RRULE[s.freq];
      // the 31st: use each month's last day (calendars skip months without a 31st)
      if (rule && s.freq !== "yearly" && s.freq !== "weekly" && (s.day || parse(s.due).getDate()) === 31) {
        rule += ";BYMONTHDAY=-1";
      }
      L.push(
        "BEGIN:VEVENT",
        "UID:" + s.id + "@e-office-suite",
        "DTSTAMP:" + stamp,
        "DTSTART;VALUE=DATE:" + s.due.replace(/-/g, ""),
        "DTEND;VALUE=DATE:" + iso(end).replace(/-/g, ""),
        "SUMMARY:" + icsText(s.title),
      );
      if (s.note) L.push("DESCRIPTION:" + icsText(s.note));
      if (rule) L.push("RRULE:" + rule);
      L.push(
        "BEGIN:VALARM",
        "ACTION:DISPLAY",
        "DESCRIPTION:" + icsText(s.title),
        "TRIGGER:" + (remind ? "-P" + remind + "D" : "PT0S"),
        "END:VALARM",
        "END:VEVENT",
      );
    });
    L.push("END:VCALENDAR");
    var blob = new Blob([L.map(fold).join("\r\n") + "\r\n"], { type: "text/calendar;charset=utf-8" });
    var url = URL.createObjectURL(blob);
    var a = document.createElement("a");
    a.href = url;
    a.download = "office_schedules.ics";
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    note(
      "Downloaded office_schedules.ics with " + list.length + " schedule(s). Open it, or import it in Google Calendar " +
        "(Settings → Import) or Outlook. Download it again after you change the schedules.",
      "ok",
    );
  }

  return {
    KEY: KEY,
    icsText: icsText,
    fold: fold,
    mount: mount,
    render: render,
    load: load,
    nextDue: nextDue,
    status: status,
    dueCount: dueCount,
  };
})();
