/* e-Office Suite - templates and mail-merge tools.

   A template is a reusable starting point: the whole form (as a draft
   holds it) saved under a name, usually written with {placeholders} that
   match the column headers of a data sheet. Templates are stored with the
   drafts (common/drafts.js, store "templates").

   In each app this adds, in place of the old Template dropdown (Template ▾):
     Create template     saves the current form (asks for a name), or updates
                         the template the draft was started from; with an
                         empty form it first shows what to fill in
     Templates           search, categories, recently used; use / edit, and under
                         ⋯ duplicate / update / delete (with Undo);
                         download / upload
     Fill in details     a box for each {placeholder}; opens by itself for a
                         new draft from a template without a data sheet
   and in the Mail Merge panel:
     a check of the form's {placeholders} against the sheet's columns,
     Open data sheet (an older template's Google Sheet link).
   A template can link a saved data sheet (Settings -> Data sheets,
   common/datasheets.js): {wb, wbName, sheet} in tpl.dataSheet. A draft
   started from it loads that sheet in Mail Merge by itself. Download
   templates puts the linked sheets in the file; Upload templates saves them.

   The suite page (index.html) loads this file too, for its Templates tab:
   mount(el, { openTemplate }) and show() list the templates of every app.

   Placeholders match column headers ignoring capital letters
   ({name} = "Name"); spelling and spaces must match. Near misses are
   pointed out by the check.
*/
var OfficeTemplates = (function () {
  var D = window.OfficeDrafts;
  var IGNORE = { collegename: 1 }; // Proceedings fills {collegeName} itself
  var SKIP_KEYS = { dataSheets: 1, copyOptions: 1 };

  function esc(s) {
    return String(s == null ? "" : s)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  /* ── placeholders ── */
  // {Name} in any text of the form (not {{TABLE_1}}), in order, no repeats
  function placeholders(data) {
    var seen = {};
    var out = [];
    (function walk(v, key) {
      if (key && SKIP_KEYS[key]) return;
      if (typeof v === "string") {
        var re = /(?<!\{)\{([^{}\n]{1,60})\}(?!\})/g;
        var m;
        while ((m = re.exec(v))) {
          var name = m[1].trim();
          var k = name.toLowerCase();
          if (!name || IGNORE[k] || seen[k]) continue;
          seen[k] = 1;
          out.push(name);
        }
      } else if (Array.isArray(v)) {
        v.forEach(function (x) {
          walk(x);
        });
      } else if (v && typeof v === "object") {
        Object.keys(v).forEach(function (k) {
          walk(v[k], k);
        });
      }
    })(data);
    return out;
  }

  // the form's data with the {placeholders} in values ({name in small letters: text}) filled
  function fillIn(v, values, key) {
    if (key && SKIP_KEYS[key]) return v;
    if (typeof v === "string") {
      return v.replace(/(?<!\{)\{([^{}\n]{1,60})\}(?!\})/g, function (all, name) {
        var k = name.trim().toLowerCase();
        return Object.prototype.hasOwnProperty.call(values, k) ? values[k] : all;
      });
    }
    if (Array.isArray(v)) return v.map(function (x) {
      return fillIn(x, values);
    });
    if (v && typeof v === "object") {
      var o = {};
      Object.keys(v).forEach(function (k) {
        o[k] = fillIn(v[k], values, k);
      });
      return o;
    }
    return v;
  }

  function loose(s) {
    return String(s).toLowerCase().replace(/[^a-z0-9ഀ-ൿ]/g, "");
  }
  function distance(a, b) {
    a = a.toLowerCase();
    b = b.toLowerCase();
    var prev = [];
    for (var j = 0; j <= b.length; j++) prev[j] = j;
    for (var i = 1; i <= a.length; i++) {
      var cur = [i];
      for (var k = 1; k <= b.length; k++) {
        cur[k] = Math.min(prev[k] + 1, cur[k - 1] + 1, prev[k - 1] + (a[i - 1] === b[k - 1] ? 0 : 1));
      }
      prev = cur;
    }
    return prev[b.length];
  }
  function closest(name, headers) {
    var l = loose(name);
    for (var i = 0; i < headers.length; i++) if (loose(headers[i]) === l) return headers[i];
    var best = null;
    var bestD = 3;
    headers.forEach(function (h) {
      var d = distance(name, h);
      if (d < bestD) {
        bestD = d;
        best = h;
      }
    });
    return best;
  }

  /* ── styles ── */
  var CSS =
    ".tpl-menu-item{display:block;width:100%;text-align:left;border:none;background:none;border-radius:8px;padding:9px 12px;font-family:inherit;color:#2c3e50;cursor:pointer}" +
    ".tpl-menu-item:hover,.tpl-menu-item:focus-visible{background:#eef4fb}" +
    ".tpl-menu-item b{display:block;font-size:14px;font-weight:600}" +
    ".tpl-menu-item small{display:block;font-size:12px;color:#7f8c8d;margin-top:1px}" +
    ".tpl-make{background:#eef4fb;border:1px solid #d5e3f1;border-left:4px solid #2980b9;border-radius:8px;padding:11px 14px;margin:0 0 14px;font-size:13px;line-height:1.55;color:#2c3e50;position:sticky;top:0;z-index:5}" +
    ".tpl-make-how{margin:0 0 8px}" +
    ".tpl-make.has-sheet .tpl-make-how{display:none}" +
    ".tpl-make-sheet{display:flex;flex-wrap:wrap;align-items:center;gap:8px}" +
    ".tpl-make-sheet label{font-weight:600;margin:0}" +
    "#tplMake select{flex:0 1 200px;min-width:0;width:auto;height:auto;padding:5px 8px;border:1px solid #cfd8dc;border-radius:7px;font:inherit;background:#fff}" +
    "#tplMake .btn{margin:0;padding:6px 12px;font-size:13px}" +
    ".tpl-make-end{display:flex;gap:8px;margin-left:auto}" +
    ".tpl-make-ph{margin-top:7px;border-top:1px solid #d5e3f1;padding-top:5px}" +
    ".tpl-make-ph>div{max-height:62px;overflow-y:auto}" +
    ".tpl-make-ph small{color:#5d6d7e}" +
    ".tpl-info{display:block;margin-top:6px;font-size:12px;color:#5d6d7e;line-height:1.5}" +
    ".tpl-chip{display:inline-block;background:#eef4fb;color:#2c3e50;border-radius:10px;padding:0 7px;margin:1px 2px;font-size:11.5px;font-family:inherit}" +
    ".tpl-chip.bad{background:#fdecea;color:#c0392b}" +
    ".tpl-list{list-style:none;margin:10px 0 0;padding:0;max-height:52vh;overflow-y:auto}" +
    ".tpl-item{border:1px solid #e3e9ed;border-radius:10px;padding:10px 12px;margin-bottom:8px;background:#fbfcfd}" +
    ".tpl-item strong{color:#2c3e50}" +
    ".tpl-item small{display:block;color:#7f8c8d;font-size:12px;margin-top:2px;word-break:break-all}" +
    ".tpl-item .tpl-subject{color:#34495e;font-size:13px;margin-top:3px;overflow-wrap:anywhere}" +
    ".tpl-search{width:100%;padding:8px 10px;margin-top:10px;border:1px solid #cfd8dc;border-radius:7px;font-size:14px;font-family:inherit}" +
    ".tpl-head{font-size:12px;font-weight:600;color:#5d6d7e;margin:4px 2px 6px;list-style:none}" +
    ".tpl-item[hidden],.tpl-head[hidden]{display:none}" +
    ".tpl-cats{display:flex;flex-wrap:wrap;gap:6px;margin-top:10px}" +
    ".tpl-cats:empty{display:none}" +
    ".tpl-cat{border:1px solid #d5dde3;background:#fff;color:#2c3e50;border-radius:50px;padding:4px 12px;font-size:12.5px;font-family:inherit;cursor:pointer}" +
    ".tpl-cat span{color:#7f8c8d;margin-left:3px}" +
    ".tpl-cat[aria-pressed=true]{background:#2c3e50;border-color:#2c3e50;color:#fff}" +
    ".tpl-cat[aria-pressed=true] span{color:rgba(255,255,255,.75)}" +
    ".tpl-more[hidden]{display:none}" +
    ".tpl-undo{display:flex;flex-wrap:wrap;align-items:center;gap:8px;background:#fff7e6;border:1px solid #f3dcae;border-radius:8px;padding:8px 12px;margin:10px 0;font-size:13px;color:#2c3e50}" +
    ".tpl-undo span{flex:1;min-width:0;overflow-wrap:anywhere}" +
    ".tpl-undo button{border:1px solid #2980b9;background:#2980b9;color:#fff;border-radius:7px;padding:5px 14px;font-size:13px;font-weight:600;font-family:inherit;cursor:pointer}" +
    ".tpl-undo button[data-act=undoclose]{background:none;border-color:transparent;color:#5d6d7e;padding:5px 8px}" +
    ".tpl-origin{background:#eef4fb;border:1px solid #d5e3f1;border-radius:8px;padding:10px 12px;margin-bottom:14px}" +
    ".tpl-form .tpl-origin p{margin:0 0 8px;color:#2c3e50}" +
    ".tpl-form .tpl-origin small{display:block;margin-top:6px;font-size:12px;color:#5d6d7e}" +
    ".tpl-btns{display:flex;flex-wrap:wrap;gap:6px;margin-top:8px}" +
    ".tpl-form label{display:block;font-size:12.5px;font-weight:600;color:#5d6d7e;margin:10px 0 4px}" +
    ".tpl-form input{width:100%;padding:8px 10px;border:1px solid #cfd8dc;border-radius:7px;font-size:14px;font-family:inherit}" +
    ".tpl-form textarea{width:100%;padding:8px 10px;border:1px solid #cfd8dc;border-radius:7px;font-size:14px;line-height:1.5;font-family:inherit;resize:vertical;min-height:39px;overflow:hidden}" +
    ".tpl-fill-btn{border:1px solid #2980b9;background:#2980b9;color:#fff;border-radius:12px;padding:2px 11px;margin:1px 4px;font-size:12px;font-weight:600;font-family:inherit;cursor:pointer}" +
    ".tpl-form p{font-size:12.5px;color:#7f8c8d;margin-top:6px;line-height:1.5}" +
    ".tpl-foot{display:flex;flex-wrap:wrap;gap:8px;margin-top:14px;padding-top:12px;border-top:1px solid #e3e9ed}" +
    ".merge-check{margin:8px 0;padding:9px 11px;border-radius:8px;background:#f4f8fb;font-size:12.5px;line-height:1.55;color:#2c3e50}" +
    ".merge-check.warn{background:#fff7e6}" +
    ".merge-check .ok{color:#1e8449;font-weight:600}" +
    ".merge-check .bad{color:#c0392b;font-weight:600}" +
    ".merge-check .muted{color:#7f8c8d}" +
    ".sheet-row{display:flex;flex-wrap:wrap;gap:6px;align-items:center;margin-top:8px}" +
    ".sheet-row small{flex-basis:100%;color:#7f8c8d;font-size:11.5px}" +
    ".tpl-form select{width:100%;padding:8px 10px;border:1px solid #cfd8dc;border-radius:7px;font-size:14px;font-family:inherit;background:#fff}" +
    ".merge-source{display:block;margin-bottom:4px;font-weight:600}";
  function addStyles() {
    if (document.getElementById("tplStyles")) return;
    var st = document.createElement("style");
    st.id = "tplStyles";
    st.textContent = CSS;
    document.head.appendChild(st);
  }

  /* ── categories: one word or two on a template (tpl.category), e.g. Salary ── */
  var CAT_IDEAS = ["Salary", "Purchase", "Leave", "Allotment", "Certificates", "General"];
  var NO_CAT = "-"; // the "No category" filter

  function catOf(t) {
    return String(t.category || "").trim();
  }
  function catKey(t) {
    return catOf(t).toLowerCase();
  }
  // [{ key, name, count }] by name; empty when no template has a category
  function categories(list) {
    var by = {};
    list.forEach(function (t) {
      var k = catKey(t);
      if (!k) return;
      by[k] = by[k] || { key: k, name: catOf(t), count: 0 };
      by[k].count++;
    });
    return Object.keys(by).map(function (k) {
      return by[k];
    }).sort(function (a, b) {
      return a.name.localeCompare(b.name);
    });
  }
  function inCat(t, cur) {
    return !cur || (cur === NO_CAT ? !catKey(t) : catKey(t) === cur);
  }
  // the filter still has templates; if not, show all
  function validCat(list, cur) {
    return cur && categories(list).length && list.some(function (t) {
      return inCat(t, cur);
    }) ? cur : "";
  }
  function catChips(list, cur) {
    var cats = categories(list);
    if (!cats.length) return "";
    var none = list.filter(function (t) {
      return !catKey(t);
    }).length;
    var all = [{ key: "", name: "All categories", count: list.length }].concat(cats);
    if (none) all.push({ key: NO_CAT, name: "No category", count: none });
    return all.map(function (c) {
      return (
        '<button type="button" class="tpl-cat" data-cat="' + esc(c.key) + '" aria-pressed="' + (c.key === cur) + '">' +
        esc(c.name) + " <span>" + c.count + "</span></button>"
      );
    }).join("");
  }
  function catField(id, value) {
    return (
      '<label for="' + id + '">Category (optional)</label>' +
      '<input id="' + id + '" list="' + id + 'List" value="' + esc(value || "") + '" autocomplete="off" maxlength="40" placeholder="Type a new one or choose, e.g. Salary">' +
      '<datalist id="' + id + 'List"></datalist>'
    );
  }
  // the categories in use in any app first, then some ideas
  function fillCats(id) {
    var dl = document.getElementById(id + "List");
    if (!dl) return;
    D.tplList().then(function (all) {
      var names = categories(all).map(function (c) {
        return c.name;
      });
      CAT_IDEAS.forEach(function (c) {
        if (!names.some(function (n) {
          return n.toLowerCase() === c.toLowerCase();
        })) names.push(c);
      });
      dl.innerHTML = names.map(function (n) {
        return '<option value="' + esc(n) + '"></option>';
      }).join("");
    }, function () {});
  }
  // "salary" typed where "Salary" is in use joins it
  function sameSpelling(value) {
    var v = String(value || "").replace(/\s+/g, " ").trim();
    if (!v) return Promise.resolve("");
    return D.tplList().then(function (all) {
      var have = categories(all).filter(function (c) {
        return c.key === v.toLowerCase();
      })[0];
      return have ? have.name : v;
    });
  }

  /* ── the template bar in the form ── */
  var oldGroup = null;

  // the bar shows only the placeholder line; the templates are in their window
  function renderBar() {
    updateInfo();
  }

  function updateInfo() {
    var info = document.getElementById("tplInfo");
    if (!info) return;
    var o = D.getOrigin();
    var ph = [];
    try {
      ph = placeholders(APP.getDraftData());
    } catch (e) {}
    var parts = [];
    if (o && o.templateId) parts.push("From template <b>" + esc(o.templateName) + "</b>.");
    if (ph.length) {
      parts.push(
        "Placeholders: " +
          ph.map(function (p) {
            return '<span class="tpl-chip">{' + esc(p) + "}</span>";
          }).join("") +
          ' <button type="button" class="tpl-fill-btn" data-fill="1">✍ Fill in</button> or use 📊 Mail Merge.',
      );
    }
    info.innerHTML = parts.join(" ");
    info.style.display = parts.length ? "" : "none";
  }

  function addBar() {
    var anchor = document.getElementById("templateSelect") || document.getElementById("documentType");
    oldGroup = anchor && anchor.closest(".form-group");
    if (!oldGroup || document.getElementById("tplBar")) return;
    Array.prototype.forEach.call(oldGroup.children, function (c) {
      c.style.display = "none";
    });
    var bar = document.createElement("div");
    bar.className = "tpl-bar";
    bar.id = "tplBar";
    bar.innerHTML =
      '<button type="button" class="tpl-menu-item" data-tpl="manage"><b>📑 Templates</b><small>Choose one for a new draft, edit or delete</small></button>' +
      '<button type="button" class="tpl-menu-item" data-tpl="save"><b>💾 Create template</b><small>Save this form to use again</small></button>' +
      '<small class="tpl-info" id="tplInfo" style="display:none"></small>';
    oldGroup.insertBefore(bar, oldGroup.firstChild);
    bar.style.display = "";
    bar.addEventListener("click", function (e) {
      var b = e.target.closest("[data-tpl]");
      if (!b) return;
      var act = b.getAttribute("data-tpl");
      if (act === "save") createTemplate();
      if (act === "manage") openWindow();
    });
    // the line moves out of the bar (common/app-bar.js), so it has its own listener
    document.getElementById("tplInfo").addEventListener("click", function (e) {
      if (e.target.closest("[data-fill]")) fillDialog();
    });
    // placeholders listed under the bar follow the form
    var t = null;
    document.addEventListener("input", function (e) {
      if (!e.target.closest || !e.target.closest("#formPanel")) return;
      clearTimeout(t);
      t = setTimeout(function () {
        updateInfo();
        if (typeof mergeState !== "undefined" && mergeState.headers.length) afterMergeLoad(); // the check follows too
      }, 600);
    }, true);
    renderBar();
  }

  /* ── Fill in details: a box for each {placeholder} ── */
  function fillDialog() {
    var names = placeholders(APP.getDraftData());
    if (!names.length) {
      showToast("There are no {placeholders} left to fill in.");
      return;
    }
    showModal(
      "Fill in details",
      '<div class="tpl-form" id="tplFill">' +
        "<p>Type each detail once; it goes everywhere its {placeholder} is in the draft. A box left empty keeps its placeholder, to fill in later.</p>" +
        names.map(function (n, i) {
          return '<label for="tplFill' + i + '">' + esc(n) + "</label>" + '<textarea id="tplFill' + i + '" rows="1" autocomplete="off"></textarea>';
        }).join("") +
        "<p><b>Enter</b> goes to the next box; <b>Shift + Enter</b> starts a new line.</p>" +
        '<div class="tpl-btns"><button type="button" class="btn btn-success btn-small" id="tplFillBtn">Fill the draft</button>' +
        '<button type="button" class="btn btn-small" onclick="closeModal()">Not now</button></div></div>',
    );
    var boxes = Array.prototype.slice.call(document.querySelectorAll("#tplFill textarea"));
    var btn = document.getElementById("tplFillBtn");
    boxes.forEach(function (box, i) {
      box.addEventListener("input", function () {
        box.style.height = "auto";
        box.style.height = box.scrollHeight + 2 + "px";
      });
      box.addEventListener("keydown", function (e) {
        if (e.key !== "Enter" || e.shiftKey || e.isComposing) return;
        e.preventDefault();
        (boxes[i + 1] || btn).focus();
      });
    });
    boxes[0].focus();
    btn.onclick = function () {
      var values = {};
      var n = 0;
      boxes.forEach(function (box, i) {
        var v = box.value.trim();
        if (!v) return;
        values[names[i].toLowerCase()] = v;
        n++;
      });
      if (!n) {
        showToast("Type at least one detail, or choose Not now.", "error");
        boxes[0].focus();
        return;
      }
      closeModal();
      APP.applyDraftData(fillIn(APP.getDraftData(), values));
      updateInfo();
      D.saveNow();
      var left = names.length - n;
      showToast("Filled in " + n + " detail" + (n === 1 ? "" : "s") + "." + (left ? " " + left + " placeholder" + (left === 1 ? " is" : "s are") + " still empty." : ""));
    };
  }

  // A new draft from a template asks for its details at once, unless a data
  // sheet fills them (mail merge)
  function askDetails() {
    var o = D.getOrigin();
    var id = new URLSearchParams(location.search).get("template");
    if (!id || !o || o.templateId !== id || o.dataSheet || o.sheetUrl) return;
    if (placeholders(APP.getDraftData()).length) fillDialog();
  }

  /* ── the saved data sheet a template uses ── */
  var DS = window.OfficeData || null;
  var sheetsCache = []; // the saved workbooks, as last listed

  function dataSelectHtml(id, attr) {
    if (!DS) return "";
    return '<select id="' + id + '"' + (attr || "") + '><option value="">Loading…</option></select>';
  }

  // fill a select with the saved sheets, the link given selected
  function fillDataSelect(sel, ref) {
    if (!DS || !sel) return Promise.resolve();
    return DS.list().then(
      function (all) {
        sheetsCache = all;
        sel.innerHTML = DS.optionsHtml(all, ref, all.length ? "None" : "None (upload a workbook in Settings → Data sheets)");
      },
      function (err) {
        sel.innerHTML =
          '<option value="">Saved data sheets could not be read: ' + esc(err && err.message ? err.message : "unknown error") + "</option>";
      },
    );
  }

  function selectedRef(sel, fallback) {
    if (!DS || !sel) return fallback || null;
    return DS.refFromValue(sel.value, sheetsCache, fallback);
  }

  // Replace a template's content with the form (its name and data sheet stay).
  // Resolves to true when it was replaced.
  function updateContent(id) {
    return D.tplGet(id).then(function (t) {
      if (!t) {
        showToast("That template is no longer in this browser.", "error");
        return false;
      }
      var data = APP.getDraftData();
      var now = placeholders(data).map(function (p) {
        return p.toLowerCase();
      });
      // a draft with the details already typed in no longer has the placeholders
      var lost = placeholders(t.data).filter(function (p) {
        return now.indexOf(p.toLowerCase()) === -1;
      });
      var ask =
        'Replace the saved content of "' + t.name + '" with what is in the form now?' +
        (lost.length
          ? "\n\nThe form does not have these placeholders, so the template will lose them: " +
            lost.map(function (p) {
              return "{" + p + "}";
            }).join(", ")
          : "");
      if (!confirm(ask)) return false;
      t.data = data;
      t.updated = Date.now();
      return D.tplPut(t).then(function () {
        showToast("Template updated: " + t.name);
        return true;
      });
    });
  }
  function saveFailed(err) {
    showToast("Could not save the template. " + (err && err.message ? err.message : ""), "error");
  }

  /* ── Create template ──
     Clicked on an empty form, there is nothing to save yet: a note at the top
     of the form says what to do, with its own Save template button. Until
     then the form is not kept as a draft (common/drafts.js, pause). */
  var BODY_IDS = ["letterBody", "orderBodyText"];
  var TITLE_IDS = ["documentTitle", "noticeTitle", "subject"];

  function firstField(ids) {
    for (var i = 0; i < ids.length; i++) {
      var f = document.getElementById(ids[i]);
      if (f) return f;
    }
    return null;
  }
  function isEmpty(ids) {
    var f = firstField(ids);
    return !f || !f.value.trim();
  }

  function createTemplate() {
    if (!isEmpty(BODY_IDS)) return saveDialog();
    startMaking();
  }

  function startMaking() {
    var formBody = document.querySelector("#formPanel .panel-body");
    if (!formBody) return;
    if (!document.getElementById("tplMake")) {
      var what = APP.draftApp === "letter" ? "the subject and the letter body" : "the title and the text";
      var box = document.createElement("div");
      box.className = "tpl-make";
      box.id = "tplMake";
      box.setAttribute("role", "status");
      box.innerHTML =
        '<p class="tpl-make-how"><b>Creating a template.</b> Type ' + what +
        " as they should be in every draft. Where a detail changes each time, put its name in braces, e.g. <b>{Name}</b> or <b>{Amount}</b>.</p>" +
        '<div class="tpl-make-sheet">' +
        (DS
          ? '<label for="tplMakeData">Data sheet</label>' + dataSelectHtml("tplMakeData") +
            '<button type="button" class="btn btn-small" data-make="upload" title="Upload an Excel or CSV file. It is saved in this browser, with the others in Settings → Data sheets">⬆ Upload</button>' +
            '<input type="file" id="tplMakeFile" accept=".xlsx,.xls,.csv" hidden>'
          : "") +
        '<span class="tpl-make-end"><button type="button" class="btn btn-success btn-small" data-make="save">Save template</button>' +
        '<button type="button" class="btn btn-small" data-make="cancel">Cancel</button></span></div>' +
        '<div class="tpl-make-ph" id="tplMakePh" hidden></div>';
      formBody.insertBefore(box, formBody.firstChild);
      box.addEventListener("click", function (e) {
        var b = e.target.closest("[data-make]");
        if (!b) return;
        if (b.getAttribute("data-make") === "cancel") {
          stopMaking();
          D.saveNow(); // from now on it is an ordinary draft
        } else if (b.getAttribute("data-make") === "upload") {
          document.getElementById("tplMakeFile").click();
        } else if (isEmpty(BODY_IDS)) {
          showToast("The " + (APP.draftApp === "letter" ? "letter body" : "text") + " is still empty. Type it first, then save the template.", "error");
          firstField(BODY_IDS).focus();
        } else {
          saveDialog();
        }
      });
      D.pause(true);
      if (DS) {
        document.getElementById("tplMakeData").addEventListener("change", function () {
          var ref = selectedRef(this, null);
          if (ref) DS.loadRef(ref).then(showMakeSheet);
          else clearMergeData();
        });
        document.getElementById("tplMakeFile").addEventListener("change", function () {
          var file = this.files[0];
          this.value = "";
          if (file) uploadMakeSheet(file);
        });
      }
      showMakeSheet();
    }
    formBody.scrollTop = 0;
    var title = firstField(TITLE_IDS);
    (title && !title.value.trim() ? title : firstField(BODY_IDS)).focus({ preventScroll: true });
  }

  // the sheet is saved with the others (Settings → Data sheets), so that the
  // template can load it again
  function uploadMakeSheet(file) {
    DS.upload(file).then(function (res) {
      if (!res) return;
      var sheets = res.wb.sheets.filter(function (s) {
        return s.rows.length;
      });
      if (sheets.length === 1) return DS.loadRef({ wb: res.wb.id, wbName: res.wb.name, sheet: sheets[0].name });
      return showMakeSheet().then(function () {
        if (!sheets.length) return showToast("“" + res.wb.name + "” has no rows below its column names.", "error");
        showToast("Saved “" + res.wb.name + "”. It has " + sheets.length + " sheets: choose the one to use.");
        var sel = document.getElementById("tplMakeData");
        if (sel) sel.focus();
      });
    }).catch(function (err) {
      showToast(err && err.message ? err.message : "Could not read the file.", "error");
    });
  }

  // the note's data sheet and its {placeholders}: the note stays in sight
  // while the form is scrolled, the mail merge table does not
  function showMakeSheet() {
    var box = document.getElementById("tplMakePh");
    if (!box) return Promise.resolve();
    var heads = (typeof mergeState !== "undefined" && mergeState.headers) || [];
    box.hidden = !heads.length;
    box.innerHTML = heads.length
      ? "<div><small>Click to copy, then Ctrl+V:</small> " +
        heads.map(function (h) {
          return '<button type="button" class="ph-copy tpl-chip" data-ph="' + esc(h) + '">{' + esc(h) + "}</button>";
        }).join("") + "</div>"
      : "";
    // with a sheet the note is only the controls and the placeholders
    document.getElementById("tplMake").classList.toggle("has-sheet", !!heads.length);
    roomForNote();
    return fillDataSelect(document.getElementById("tplMakeData"), mergeState.source);
  }
  // a field that gets the cursor is scrolled to below the note, not under it
  function roomForNote() {
    var formBody = document.querySelector("#formPanel .panel-body");
    var box = document.getElementById("tplMake");
    if (formBody) formBody.style.scrollPaddingTop = box ? box.offsetHeight + 34 + "px" : "";
  }
  window.addEventListener("resize", roomForNote);
  document.addEventListener("officemerge:loaded", showMakeSheet);
  document.addEventListener("officemerge:cleared", showMakeSheet);

  function stopMaking() {
    var box = document.getElementById("tplMake");
    if (!box) return false;
    box.remove();
    roomForNote();
    D.pause(false);
    return true;
  }
  // the template is saved: the form's text is in it, so it is not kept as a draft too
  function madeTemplate() {
    if (stopMaking()) D.detach();
  }

  function saveDialog() {
    var o = D.getOrigin() || {};
    // the template this draft was started from, if it is still here
    var from = o.templateId ? D.tplGet(o.templateId) : Promise.resolve(null);
    return from.catch(function () {
      return null;
    }).then(function (t) {
      openSaveDialog(o, t);
    });
  }

  function openSaveDialog(o, from) {
    var data = APP.getDraftData();
    var ph = placeholders(data);
    showModal(
      "Create template",
      '<div class="tpl-form">' +
        (from
          ? '<div class="tpl-origin"><p>This draft was started from the template <b>' + esc(from.name) + "</b>.</p>" +
            '<button type="button" class="btn btn-primary btn-small" id="tplUpdateBtn">Update “' + esc(from.name) + "”</button>" +
            "<small>Puts what is in the form into that template. Its name, category and data sheet stay the same.</small></div>"
          : "") +
        '<label for="tplName">' + (from ? "Or save as a new template: name" : "Name for this template") + "</label>" +
        '<input id="tplName" value="" autocomplete="off" placeholder="Type a name, e.g. Guest lecturer salary">' +
        catField("tplCat", from ? catOf(from) : "") +
        (DS
          ? '<label for="tplData">Data sheet for mail merge (optional)</label>' + dataSelectHtml("tplData") +
            "<p>A draft started from the template loads this sheet in Mail merge by itself.</p>"
          : "") +
        "<p>" +
        (ph.length
          ? "Placeholders in this form: " + ph.map(function (p) {
              return '<span class="tpl-chip">{' + esc(p) + "}</span>";
            }).join("") + ". The sheet needs a column with each of these names."
          : "Tip: write <b>{Column name}</b> where a value from the data sheet should go, e.g. {Name} or {Amount}.") +
        "</p>" +
        '<div class="tpl-btns"><button type="button" class="btn btn-success btn-small" id="tplSaveBtn">' + (from ? "Save as new" : "Save template") + "</button>" +
        '<button type="button" class="btn btn-small" onclick="closeModal()">Cancel</button></div></div>',
    );
    var nameEl = document.getElementById("tplName");
    fillCats("tplCat");
    nameEl.focus(); // left empty: the name is asked for, not taken from the subject
    if (from) {
      document.getElementById("tplUpdateBtn").onclick = function () {
        updateContent(from.id).then(function (done) {
          if (!done) return;
          closeModal();
          madeTemplate();
          renderBar();
        }).catch(saveFailed);
      };
    }
    var startRef = (typeof mergeState !== "undefined" && mergeState.source) || o.dataSheet || null;
    var dataEl = document.getElementById("tplData");
    fillDataSelect(dataEl, startRef);
    document.getElementById("tplSaveBtn").onclick = function () {
      var name = nameEl.value.trim();
      var ref = dataEl ? selectedRef(dataEl, startRef) : startRef;
      if (!name) {
        showToast("Enter a name for the template.", "error");
        nameEl.focus();
        return;
      }
      var category = "";
      sameSpelling(document.getElementById("tplCat").value).then(function (c) {
        category = c;
        return D.tplList(APP.draftApp);
      }).then(function (list) {
        var same = list.filter(function (t) {
          return t.name.toLowerCase() === name.toLowerCase();
        })[0];
        if (same && !confirm('A template called "' + same.name + '" already exists. Replace it with this form?')) return;
        var now = Date.now();
        var tpl = same
          ? Object.assign({}, same, { name: name, data: data, dataSheet: ref, updated: now })
          : { id: D.newId(), app: APP.draftApp, name: name, data: data, sheetUrl: "", dataSheet: ref, created: now, updated: now };
        // a saved sheet takes the place of an older Google Sheet link
        if (ref) tpl.sheetUrl = "";
        // left empty when replacing: the template keeps the category it has
        if (category) tpl.category = category;
        return D.tplPut(tpl).then(function () {
          closeModal();
          madeTemplate();
          showToast((same ? "Template updated: " : "Template saved: ") + name);
          renderBar();
          refreshSheetRow();
        });
      }).catch(saveFailed);
    };
  }

  /* ── Templates window ── */
  var editingId = null;
  var query = ""; // the search box, kept while the window is redrawn
  var winCat = ""; // the category chosen in the window
  var RECENT_MAX = 5;

  function findable(s) {
    return D.newChillu(s).toLowerCase().replace(/[\u200c\u200d]/g, "");
  }

  // the title or subject, shown in the lists; the text is for the search only
  function preview(t) {
    var d = t.data || {};
    var subject = String(d.documentTitle || d.noticeTitle || d.subject || d.orderNumber || d.refNumber || "").trim();
    var text = String(d.letterBody || d.orderBodyText || "")
      .replace(/\{\{[^{}]*\}\}|\[TABLE_\d+\]/g, " [table] ")
      .replace(/<[^<>]*>/g, " ")
      .replace(/\*\*/g, "")
      .replace(/\s+/g, " ")
      .trim();
    return { subject: subject, text: text };
  }

  // the ones used last (newest first), and the others as listed (A-Z)
  function splitRecent(list) {
    var recent = list
      .filter(function (t) {
        return t.used;
      })
      .sort(function (a, b) {
        return b.used - a.used;
      })
      .slice(0, RECENT_MAX);
    return {
      recent: recent,
      others: list.filter(function (t) {
        return recent.indexOf(t) === -1;
      }),
    };
  }

  function openWindow() {
    editingId = null;
    query = "";
    winCat = "";
    showWindow();
  }

  function showWindow() {
    D.tplList(APP.draftApp).then(function (list) {
      winCat = validCat(list, winCat);
      var parts = splitRecent(list);
      var recent = parts.recent;
      var others = parts.others;
      var html =
        '<p class="draft-hint" style="margin:0">Choosing <b>Use</b> starts a new draft from the template; your current draft stays saved.</p>' + undoHtml();
      if (!list.length) {
        html += '<p class="draft-empty">No templates yet. Fill in the form (with {placeholders} where data goes) and choose Template ▾ → 💾 Create template.</p>';
      } else {
        html +=
          '<input type="search" class="tpl-search" id="tplSearch" autocomplete="off" aria-label="Search templates" placeholder="Search: any word in the name, subject or text">' +
          '<div class="tpl-cats" role="group" aria-label="Category">' + catChips(list, winCat) + "</div>" +
          '<p class="draft-empty" id="tplNoMatch" hidden>No template matches.</p>' +
          '<ul class="tpl-list">';
        recent.concat(others).forEach(function (t, i) {
          if (recent.length && i === 0) html += '<li class="tpl-head">Recently used</li>';
          if (recent.length && i === recent.length) html += '<li class="tpl-head">Other templates (A–Z)</li>';
          var ph = placeholders(t.data);
          var pv = preview(t);
          if (editingId === t.id) {
            html +=
              '<li class="tpl-item tpl-form" data-id="' + esc(t.id) + '">' +
              '<label for="tplEditName">Template name</label><input id="tplEditName" data-f="name" value="' + esc(t.name) + '">' +
              catField("tplEditCat", catOf(t)) +
              (DS ? "<label>Data sheet for mail merge</label>" + dataSelectHtml("tplEditData", ' data-f="data"') : "") +
              (t.sheetUrl
                ? "<p>Google Sheet link saved earlier: " + esc(t.sheetUrl) +
                  ". It is kept until you choose a saved data sheet here.</p>"
                : "") +
              '<div class="tpl-btns"><button type="button" class="btn btn-success btn-small" data-act="saveedit">Save</button>' +
              '<button type="button" class="btn btn-small" data-act="canceledit">Cancel</button></div></li>';
            return;
          }
          html +=
            '<li class="tpl-item" data-id="' + esc(t.id) + '" data-cats="' + esc(catKey(t) || NO_CAT) + '" data-find="' +
            esc(findable([t.name, catOf(t), pv.subject, pv.text, ph.join(" "), t.dataSheet && DS ? DS.refLabel(t.dataSheet) : ""].join(" "))) +
            '"><strong>' + esc(t.name) + "</strong>" +
            (pv.subject && pv.subject !== t.name ? '<div class="tpl-subject">' + esc(pv.subject) + "</div>" : "") +
            "<small>" +
            (ph.length ? ph.map(function (p) {
              return '<span class="tpl-chip">{' + esc(p) + "}</span>";
            }).join("") : "No placeholders") +
            "</small>" +
            (t.dataSheet ? "<small>📚 " + esc(DS ? DS.refLabel(t.dataSheet) : t.dataSheet.sheet) + "</small>" : "") +
            (t.sheetUrl ? "<small>📊 " + esc(t.sheetUrl) + "</small>" : "") +
            "<small>" + (catOf(t) ? "<b>" + esc(catOf(t)) + "</b> · " : "") + "Saved " + esc(D.when(t.updated)) + "</small>" +
            '<div class="tpl-btns">' +
            '<button type="button" class="btn btn-primary btn-small" data-act="use">Use</button>' +
            '<button type="button" class="btn btn-small" data-act="edit" title="Change the name, category or data sheet">Edit</button>' +
            '<button type="button" class="btn btn-small" data-act="more" aria-expanded="false" aria-label="More for ' + esc(t.name) + '" title="Duplicate, update, delete">⋯</button></div>' +
            '<div class="tpl-btns tpl-more" hidden>' +
            '<button type="button" class="btn btn-small" data-act="copy" title="Make a copy of this template to change">Duplicate</button>' +
            '<button type="button" class="btn btn-small" data-act="update" title="Replace the saved content with what is in the form now">Update with current form</button>' +
            '<button type="button" class="btn btn-danger btn-small" data-act="delete">Delete</button>' +
            "</div></li>";
        });
        html += "</ul>";
      }
      html +=
        '<div class="tpl-foot">' +
        '<button type="button" class="btn btn-small" data-act="download"' + (list.length ? "" : " disabled") + ">Download templates</button>" +
        '<button type="button" class="btn btn-small" data-act="upload">Upload templates</button>' +
        '<input type="file" id="tplUploadInput" accept=".json,application/json" hidden>' +
        '<span class="draft-hint">A file with this app\'s templates, to share or move to another computer. Templates are also in “Back up drafts &amp; templates”.</span>' +
        "</div>";
      showModal("Templates · " + (D.APP_NAMES[APP.draftApp] || ""), '<div id="tplWindow">' + html + "</div>");
      var root = document.getElementById("tplWindow");
      root.onclick = onWindowClick;
      var search = document.getElementById("tplSearch");
      if (search) {
        search.value = query;
        search.oninput = function () {
          query = this.value;
          filterList();
        };
        filterList();
        if (!editingId) search.focus();
      }
      fillCats("tplEditCat");
      var editName = document.getElementById("tplEditName");
      if (editName) {
        editName.focus();
        editName.select();
      }
      var editSel = document.getElementById("tplEditData");
      if (editSel) {
        var editing = list.filter(function (x) {
          return x.id === editingId;
        })[0];
        fillDataSelect(editSel, editing && editing.dataSheet);
      }
      document.getElementById("tplUploadInput").onchange = uploadTemplates;
    });
  }

  // show only the templates with every word typed; a heading hides with its list
  function filterList() {
    var words = findable(query).split(/\s+/).filter(Boolean);
    var head = null;
    var shown = 0;
    document.querySelectorAll("#tplWindow .tpl-list > li").forEach(function (li) {
      if (li.classList.contains("tpl-head")) {
        head = li;
        head.hidden = true;
        return;
      }
      var text = li.getAttribute("data-find");
      // the one being edited always shows
      li.hidden = text !== null && !((!winCat || li.getAttribute("data-cats") === winCat) && words.every(function (w) {
        return text.indexOf(w) !== -1;
      }));
      if (li.hidden) return;
      shown++;
      if (head) head.hidden = false;
    });
    document.getElementById("tplNoMatch").hidden = shown > 0;
  }

  /* ── delete, with Undo until the page is closed or reloaded ── */
  var deleted = []; // the templates deleted here, the last one at the end

  function undoHtml() {
    var t = deleted[deleted.length - 1];
    if (!t) return "";
    return (
      '<div class="tpl-undo" role="status"><span>Deleted “' + esc(t.name) + "”. Drafts made from it are kept.</span>" +
      '<button type="button" data-act="undo">↩ Undo</button>' +
      '<button type="button" data-act="undoclose" title="Hide this" aria-label="Hide this">✕</button></div>'
    );
  }
  function removeTemplate(id) {
    return D.tplGet(id).then(function (t) {
      if (!t) return;
      return D.tplRemove(id).then(function () {
        deleted.push(t);
      });
    });
  }
  // resolves to the template brought back
  function undoDelete() {
    var t = deleted.pop();
    if (!t) return Promise.resolve(null);
    return D.tplGet(t.id).then(function (have) {
      return have ? have : D.tplPut(t).then(function () {
        return t;
      });
    }).catch(function (err) {
      deleted.push(t);
      throw err;
    });
  }

  // a copy named "… (copy)"; resolves to it
  function duplicate(id) {
    return D.tplGet(id).then(function (t) {
      if (!t) return null;
      return D.tplList(t.app).then(function (list) {
        var names = list.map(function (x) {
          return x.name.toLowerCase();
        });
        var base = t.name.replace(/ \(copy( \d+)?\)$/, ""); // a copy of a copy: "(copy 2)"
        var name = base + " (copy)";
        for (var n = 2; names.indexOf(name.toLowerCase()) !== -1; n++) name = base + " (copy " + n + ")";
        var now = Date.now();
        var copy = Object.assign({}, t, { id: D.newId(), name: name, created: now, updated: now });
        delete copy.used;
        return D.tplPut(copy).then(function () {
          return copy;
        });
      });
    });
  }

  // ⋯ shows or hides a template's other buttons
  function toggleMore(b) {
    var box = b.closest("[data-id]").querySelector(".tpl-more");
    box.hidden = !box.hidden;
    b.setAttribute("aria-expanded", box.hidden ? "false" : "true");
  }

  function saveDetails(id, name, category, dataSel) {
    return Promise.all([D.tplGet(id), sameSpelling(category)]).then(function (r) {
      var t = r[0];
      if (!t) return;
      t.name = name;
      if (r[1]) t.category = r[1];
      else delete t.category;
      if (dataSel) {
        t.dataSheet = selectedRef(dataSel, t.dataSheet);
        if (t.dataSheet) t.sheetUrl = "";
      }
      t.updated = Date.now();
      return D.tplPut(t);
    });
  }

  function onWindowClick(e) {
    var chip = e.target.closest("[data-cat]");
    if (chip) {
      winCat = chip.getAttribute("data-cat");
      document.querySelectorAll("#tplWindow [data-cat]").forEach(function (c) {
        c.setAttribute("aria-pressed", c === chip ? "true" : "false");
      });
      filterList();
      return;
    }
    var b = e.target.closest("[data-act]");
    if (!b) return;
    var act = b.getAttribute("data-act");
    var li = b.closest("[data-id]");
    var id = li && li.getAttribute("data-id");
    if (act === "use") {
      closeModal();
      D.openTemplate(id);
    } else if (act === "edit") {
      editingId = id;
      showWindow();
    } else if (act === "canceledit") {
      editingId = null;
      showWindow();
    } else if (act === "saveedit") {
      var name = li.querySelector('[data-f="name"]').value.trim();
      var dataSel = li.querySelector('[data-f="data"]');
      if (!name) {
        showToast("Enter a name for the template.", "error");
        return;
      }
      saveDetails(id, name, document.getElementById("tplEditCat").value, dataSel).then(function () {
        editingId = null;
        showWindow();
        renderBar();
        refreshSheetRow();
      }).catch(saveFailed);
    } else if (act === "more") {
      toggleMore(b);
    } else if (act === "copy") {
      duplicate(id).then(function (copy) {
        if (!copy) return;
        editingId = copy.id;
        showWindow();
        renderBar();
        showToast("Copy made. Give it a name.");
      }).catch(saveFailed);
    } else if (act === "undo") {
      undoDelete().then(function (t) {
        if (t) showToast("Brought back: " + t.name);
        showWindow();
        renderBar();
      }).catch(saveFailed);
    } else if (act === "undoclose") {
      deleted = [];
      b.closest(".tpl-undo").remove();
    } else if (act === "update") {
      updateContent(id).then(function (done) {
        if (done) showWindow();
      }).catch(saveFailed);
    } else if (act === "delete") {
      removeTemplate(id).then(function () {
        showWindow();
        renderBar();
      }).catch(function (err) {
        showToast("Could not delete the template. " + (err && err.message ? err.message : ""), "error");
      });
    } else if (act === "download") {
      downloadTemplates(APP.draftApp);
    } else if (act === "upload") {
      document.getElementById("tplUploadInput").click();
    }
  }

  // a message in an app is a toast; on the suite page it is the line under the list
  function tell(text, kind) {
    if (page) pageNote(text, kind || "ok");
    else showToast(text, kind);
  }

  // app: the app's templates, or all of them when it is left out
  function downloadTemplates(app) {
    D.tplList(app).then(function (list) {
      var refs = list
        .map(function (t) {
          return t.dataSheet;
        })
        .filter(Boolean);
      var sheets = DS && refs.length ? DS.exportRefs(refs) : Promise.resolve([]);
      return sheets.then(function (wbs) {
        return { list: list, wbs: wbs };
      });
    }).then(function (res) {
      var list = res.list;
      list.forEach(function (t) {
        delete t.used; // when it was last used here means nothing on another computer
      });
      var out = { type: "office-suite-templates", version: 1, app: app || "all", exported: new Date().toISOString(), templates: list };
      // the data sheets the templates use, so a colleague gets them too
      if (res.wbs.length) out.dataSheets = res.wbs;
      var blob = new Blob([JSON.stringify(out, null, 2)], { type: "application/json" });
      var url = URL.createObjectURL(blob);
      var a = document.createElement("a");
      a.href = url;
      a.download = "office_suite_templates_" + (app || "all") + ".json";
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      var nSheets = res.wbs.reduce(function (n, w) {
        return n + w.sheets.length;
      }, 0);
      tell("Downloaded " + list.length + " template(s)" + (nSheets ? " with " + nSheets + " data sheet(s)" : "") + ".");
    });
  }

  function uploadTemplates() {
    var input = this;
    var file = input.files && input.files[0];
    input.value = "";
    if (!file) return;
    var r = new FileReader();
    r.onload = function () {
      var json;
      try {
        json = JSON.parse(r.result);
      } catch (e) {
        tell("Could not read the file. Choose a templates file.", "error");
        return;
      }
      if (!json || json.type !== "office-suite-templates" || !Array.isArray(json.templates)) {
        tell("This is not a templates file. (A single draft file: 📂 Drafts → Open a draft file, in its app.)", "error");
        return;
      }
      var added = 0;
      var skipped = 0;
      var shared = { map: {}, added: 0, updated: 0 };
      var sheetsIn = DS && Array.isArray(json.dataSheets) ? DS.importShared(json.dataSheets) : Promise.resolve(shared);
      sheetsIn.catch(function () {
        return shared;
      }).then(function (res) {
        shared = res;
        return Promise.all(
          json.templates
            .filter(function (t) {
              return t && t.id && t.name && t.data && D.APP_FILES[t.app];
            })
            .map(function (t) {
              // the sheet may be saved here under another id
              if (t.dataSheet && shared.map[t.dataSheet.wb]) {
                t.dataSheet = Object.assign({}, t.dataSheet, { wb: shared.map[t.dataSheet.wb] });
              }
              return D.tplGet(t.id).then(function (have) {
                if (have && (have.updated || 0) >= (t.updated || 0)) {
                  skipped++;
                  return;
                }
                added++;
                if (have && have.used) t.used = have.used;
                else delete t.used;
                return D.tplPut(t);
              });
            }),
        );
      }).then(function () {
        var sheetNote = shared.added || shared.updated
          ? " Data sheets: " + shared.added + " added" + (shared.updated ? ", " + shared.updated + " updated" : "") + " (Settings → Data sheets)."
          : "";
        tell("Templates added or updated: " + added + (skipped ? " (" + skipped + " already up to date)" : "") + "." + sheetNote);
        if (page) {
          keepNote = true;
          paintPage();
        } else {
          showWindow();
          renderBar();
        }
      });
    };
    r.readAsText(file);
  }

  /* ── the Templates tab on the suite page (index.html): every app's templates ── */
  var page = null; // { list, note, search, chips, foot, openTemplate }
  var pageApp = "all";
  var pageCat = "";
  var pageCache = [];
  var keepNote = false; // a message just given stays through the next drawing
  var PAGE_APPS = { letter: "Letter", proceedings: "Proceedings", notice: "Circular" };

  function mount(el, opts) {
    addStyles();
    el.innerHTML =
      '<div class="rd-head"><h2 id="tpTitle">📑 Templates</h2>' +
      '<input type="search" class="draft-search" id="tpSearch" autocomplete="off" placeholder="Search by name or any word in the template…" aria-label="Search templates"></div>' +
      '<div class="sc-filters" id="tpFilters" role="group" aria-label="App"></div>' +
      '<div class="sc-filters tpl-cats" id="tpCats" role="group" aria-label="Category"></div>' +
      '<div id="tpUndo"></div>' +
      '<ul class="rd-list" id="tpList"></ul>' +
      '<p class="rd-note" id="tpNote" role="status"></p>' +
      '<div class="rd-tools tp-foot"><button type="button" class="btn-sm btn-outline" id="tpDownload"></button>' +
      '<button type="button" class="btn-sm btn-outline" id="tpUpload">⬆ Upload templates</button>' +
      '<input type="file" id="tpFile" accept=".json,application/json" hidden></div>';
    page = {
      list: document.getElementById("tpList"),
      note: document.getElementById("tpNote"),
      search: document.getElementById("tpSearch"),
      openTemplate: opts.openTemplate,
    };
    page.search.addEventListener("input", drawPage);
    document.getElementById("tpFilters").addEventListener("click", function (e) {
      var b = e.target.closest("[data-app]");
      if (!b) return;
      pageApp = b.getAttribute("data-app");
      drawPage();
    });
    document.getElementById("tpCats").addEventListener("click", function (e) {
      var b = e.target.closest("[data-cat]");
      if (!b) return;
      pageCat = b.getAttribute("data-cat");
      drawPage();
    });
    document.getElementById("tpUndo").addEventListener("click", function (e) {
      var b = e.target.closest("[data-act]");
      if (!b) return;
      if (b.getAttribute("data-act") === "undoclose") {
        deleted = [];
        drawPage();
        return;
      }
      undoDelete().then(function (t) {
        if (t) pageSay("Brought back: " + t.name);
        return paintPage();
      }).catch(pageFailed);
    });
    page.list.addEventListener("click", onPageClick);
    page.list.addEventListener("keydown", function (e) {
      if (!editingId || !e.target.matches("input") || e.isComposing) return;
      if (e.key === "Enter") savePageEdit();
      if (e.key === "Escape") stopPageEdit();
    });
    document.getElementById("tpDownload").addEventListener("click", function () {
      downloadTemplates(pageApp === "all" ? "" : pageApp);
    });
    document.getElementById("tpUpload").addEventListener("click", function () {
      document.getElementById("tpFile").click();
    });
    document.getElementById("tpFile").addEventListener("change", uploadTemplates);
  }

  function pageNote(text, kind) {
    page.note.textContent = text;
    page.note.className = "rd-note" + (kind ? " " + kind : "");
  }

  // a message that stays through the next drawing of the list
  function pageSay(text) {
    pageNote(text, "ok");
    keepNote = true;
  }
  function pageFailed(err) {
    pageNote("That did not work. " + (err && err.message ? err.message : ""), "error");
  }

  // read the templates again and draw the list
  function paintPage() {
    if (!page) return Promise.resolve();
    return D.tplList().then(
      function (list) {
        pageCache = list.filter(function (t) {
          return PAGE_APPS[t.app];
        });
        pageCache.forEach(function (t) {
          t._ph = placeholders(t.data);
          t._pv = preview(t);
          t._find = findable(
            [t.name, catOf(t), t._pv.subject, t._pv.text, t._ph.join(" "), t.dataSheet && DS ? DS.refLabel(t.dataSheet) : ""].join(" "),
          );
        });
        drawPage();
      },
      function () {
        pageCache = [];
        drawPage();
        pageNote("Saved templates are not available in this browser (private window or storage blocked).", "error");
      },
    );
  }

  function pageItem(t) {
    if (editingId === t.id) {
      return (
        '<li class="tpl-item tpl-form" data-id="' + esc(t.id) + '">' +
        '<label for="tpEditName">Template name</label><input id="tpEditName" value="' + esc(t.name) + '">' +
        catField("tpEditCat", catOf(t)) +
        (DS ? '<label for="tpEditData">Data sheet for mail merge</label>' + dataSelectHtml("tpEditData") : "") +
        '<div class="tpl-btns"><button type="button" class="btn-sm btn-upload" data-act="save">Save</button>' +
        '<button type="button" class="btn-sm btn-outline" data-act="cancel">Cancel</button></div></li>'
      );
    }
    return (
      '<li class="rd-item tp-item" data-id="' + esc(t.id) + '">' +
      '<span class="rd-icon" aria-hidden="true">' + (D.APP_ICONS[t.app] || "") + "</span>" +
      '<span class="rd-info"><strong>' + esc(t.name) + "</strong>" +
      (t._pv.subject && t._pv.subject !== t.name ? '<span class="tp-subject">' + esc(t._pv.subject) + "</span>" : "") +
      "<small>" + PAGE_APPS[t.app] + (catOf(t) ? " · <b>" + esc(catOf(t)) + "</b>" : "") + " · Saved " + esc(D.when(t.updated)) +
      (t.dataSheet ? " · 📚 " + esc(DS ? DS.refLabel(t.dataSheet) : t.dataSheet.sheet) : "") +
      (t._ph.length ? " · " + t._ph.map(function (p) {
        return '<span class="tpl-chip">{' + esc(p) + "}</span>";
      }).join("") : "") +
      "</small></span>" +
      '<button type="button" class="btn-sm btn-upload" data-act="use" title="Start a new draft from this template">Use</button>' +
      '<button type="button" class="btn-sm btn-outline" data-act="edit" title="Change the name, category or data sheet">✎ Edit</button>' +
      '<button type="button" class="btn-sm btn-outline" data-act="more" aria-expanded="false" aria-label="More for ' + esc(t.name) + '" title="Duplicate, delete">⋯</button>' +
      '<span class="tpl-more tp-more" hidden><button type="button" class="btn-sm btn-outline" data-act="copy" title="Make a copy of this template to change">⧉ Duplicate</button>' +
      '<button type="button" class="btn-sm btn-outline" data-act="delete">🗑 Delete</button></span></li>'
    );
  }

  function drawPage() {
    var counts = {};
    pageCache.forEach(function (t) {
      counts[t.app] = (counts[t.app] || 0) + 1;
    });
    if (pageApp !== "all" && !counts[pageApp]) pageApp = "all";
    document.getElementById("tpFilters").innerHTML = pageCache.length
      ? ["all"].concat(Object.keys(PAGE_APPS)).filter(function (a) {
          return a === "all" || counts[a];
        }).map(function (a) {
          return (
            '<button type="button" class="sc-chip" data-app="' + a + '" aria-pressed="' + (pageApp === a) + '">' +
            (a === "all" ? "All" : PAGE_APPS[a]) + " <span>" + (a === "all" ? pageCache.length : counts[a]) + "</span></button>"
          );
        }).join("")
      : "";
    var ofApp = pageCache.filter(function (t) {
      return pageApp === "all" || t.app === pageApp;
    });
    pageCat = validCat(ofApp, pageCat);
    document.getElementById("tpCats").innerHTML = catChips(ofApp, pageCat);
    document.getElementById("tpUndo").innerHTML = undoHtml();
    var words = findable(page.search.value).split(/\s+/).filter(Boolean);
    var shown = ofApp.filter(function (t) {
      return t.id === editingId || (inCat(t, pageCat) && words.every(function (w) {
        return t._find.indexOf(w) !== -1;
      }));
    });
    var parts = splitRecent(shown);
    page.list.innerHTML =
      (parts.recent.length ? '<li class="tpl-head">Recently used</li>' + parts.recent.map(pageItem).join("") : "") +
      (parts.recent.length && parts.others.length ? '<li class="tpl-head">Other templates (A–Z)</li>' : "") +
      parts.others.map(pageItem).join("");
    var dl = document.getElementById("tpDownload");
    dl.textContent = "⬇ Download " + (pageApp === "all" ? "all" : PAGE_APPS[pageApp]) + " templates";
    dl.disabled = !pageCache.length;
    if (keepNote) {
      keepNote = false;
    } else if (!pageCache.length) {
      pageNote("No templates yet. In Letter, Proceedings or Circular, fill in the form and choose Template ▾ → 💾 Create template.", "");
    } else if (!shown.length) {
      pageNote("No template matches. Try fewer or other words.", "error");
    } else {
      pageNote(
        (shown.length < pageCache.length ? shown.length + " of " + pageCache.length : pageCache.length) + " template(s)" +
          ". To change what a template says: Use it, edit the draft, then Template ▾ → 💾 Create template → Update.",
        "",
      );
    }
    var sel = document.getElementById("tpEditData");
    if (sel) {
      fillDataSelect(sel, (pageCache.filter(function (t) {
        return t.id === editingId;
      })[0] || {}).dataSheet);
    }
    fillCats("tpEditCat");
  }

  function startPageEdit(id) {
    if (editingId !== id || !document.getElementById("tpEditName")) {
      editingId = id;
      drawPage();
    }
    var nameEl = document.getElementById("tpEditName");
    if (!nameEl) return;
    nameEl.focus();
    nameEl.select();
  }

  function stopPageEdit() {
    editingId = null;
    drawPage();
  }

  function savePageEdit() {
    var id = editingId;
    var nameEl = document.getElementById("tpEditName");
    var name = nameEl.value.trim();
    if (!name) {
      pageNote("Enter a name for the template.", "error");
      nameEl.focus();
      return;
    }
    saveDetails(id, name, document.getElementById("tpEditCat").value, document.getElementById("tpEditData")).then(function () {
      editingId = null;
      pageSay("Saved: " + name);
      return paintPage();
    }).catch(function (err) {
      pageNote("Could not save the template. " + (err && err.message ? err.message : ""), "error");
    });
  }

  function onPageClick(e) {
    var b = e.target.closest("[data-act]");
    if (!b) return;
    var act = b.getAttribute("data-act");
    var id = b.closest("[data-id]").getAttribute("data-id");
    var t = pageCache.filter(function (x) {
      return x.id === id;
    })[0];
    if (!t) return;
    if (act === "use") {
      page.openTemplate(t);
    } else if (act === "edit") {
      startPageEdit(id);
    } else if (act === "more") {
      toggleMore(b);
    } else if (act === "copy") {
      duplicate(id).then(function (copy) {
        if (!copy) return;
        pageSay("Copy made. Give it a name.");
        editingId = copy.id;
        return paintPage().then(function () {
          startPageEdit(copy.id);
        });
      }).catch(pageFailed);
    } else if (act === "cancel") {
      stopPageEdit();
    } else if (act === "save") {
      savePageEdit();
    } else if (act === "delete") {
      removeTemplate(id).then(paintPage).catch(pageFailed);
    }
  }

  // the tab was opened
  function showPage() {
    editingId = null;
    return paintPage();
  }

  // the templates changed in another tab or app: read them again
  var signalTimer = null;
  window.addEventListener("storage", function (e) {
    if (!D || e.key !== D.TPL_SIGNAL) return;
    clearTimeout(signalTimer);
    signalTimer = setTimeout(function () {
      document.dispatchEvent(new Event("officetemplates:changed"));
    }, 150);
  });

  /* ── mail merge: check, save rows, Google Sheet ── */
  function mergePanelBox() {
    var panel = document.getElementById("mergePanel");
    if (!panel) return null;
    var box = document.getElementById("mergeCheck");
    if (!box) {
      box = document.createElement("div");
      box.id = "mergeCheck";
      box.className = "merge-check";
      panel.insertBefore(box, panel.firstChild);
    }
    return box;
  }

  function afterMergeLoad() {
    var box = mergePanelBox();
    if (!box) return;
    var headers = mergeState.headers || [];
    var ph = [];
    try {
      ph = placeholders(APP.getDraftData());
    } catch (e) {}
    var lower = headers.map(function (h) {
      return h.toLowerCase().trim();
    });
    var missing = ph.filter(function (p) {
      return lower.indexOf(p.toLowerCase().trim()) === -1;
    });
    var used = {};
    ph.forEach(function (p) {
      used[p.toLowerCase().trim()] = 1;
    });
    var unused = headers.filter(function (h) {
      return !used[h.toLowerCase().trim()];
    });
    var html = "";
    if (mergeState.source) {
      html += '<span class="merge-source">📚 ' + esc(DS ? DS.refLabel(mergeState.source) : mergeState.source.sheet) + "</span>";
    }
    if (!ph.length) {
      html +=
        '<span class="muted">This draft has no {placeholders} yet. Click a blue one in the table to copy it, then paste it where its value should go.</span>';
    } else if (!missing.length) {
      html += '<span class="ok">✓ All ' + ph.length + " placeholder(s) match columns in the sheet.</span>";
    } else {
      html += '<span class="bad">⚠ ' + missing.length + " placeholder(s) have no matching column and will stay as typed:</span><br>";
      html += missing.map(function (p) {
        var c = closest(p, headers);
        return '<span class="tpl-chip bad">{' + esc(p) + "}</span>" + (c ? ' <span class="muted">— did you mean “' + esc(c) + "”?</span>" : "");
      }).join("<br>");
    }
    if (ph.length && unused.length) {
      html += '<br><span class="muted">Columns not used: ' + unused.map(esc).join(", ") + "</span>";
    }
    box.innerHTML = html;
    box.className = "merge-check" + (missing.length ? " warn" : "");
    box.style.display = "";
  }

  function afterMergeClear() {
    var box = document.getElementById("mergeCheck");
    if (box) box.style.display = "none";
  }

  function sheetUrlNow() {
    var o = D.getOrigin();
    return o && o.sheetUrl ? o.sheetUrl : "";
  }

  function openSheet() {
    var url = sheetUrlNow();
    if (url) window.open(url, "_blank", "noopener");
  }

  function refreshSheetRow() {
    var row = document.getElementById("sheetRow");
    if (!row) return;
    var url = sheetUrlNow();
    row.style.display = url ? "" : "none";
    document.getElementById("sheetHint").textContent = url
      ? "Google Sheet saved with this template: " + url +
        ". Download it as CSV there and upload it, or upload the workbook in Settings → Data sheets and link it to the template."
      : "";
  }

  function addSheetRow() {
    var section = document.querySelector(".merge-section");
    if (!section || document.getElementById("sheetRow")) return;
    var row = document.createElement("div");
    row.className = "sheet-row";
    row.id = "sheetRow";
    row.innerHTML =
      '<button type="button" class="btn btn-small" id="sheetOpenBtn" title="Open the data sheet in a new tab, then File → Download → CSV">📊 Open data sheet</button>' +
      '<small id="sheetHint"></small>';
    var panel = document.getElementById("mergePanel");
    section.insertBefore(row, panel || null);
    document.getElementById("sheetOpenBtn").onclick = openSheet;
    refreshSheetRow();
  }

  function initApp() {
    if (typeof APP === "undefined" || !APP.draftApp || !D) return;
    addStyles();
    addBar();
    addSheetRow();
    askDetails();
  }
  document.addEventListener("officedrafts:ready", initApp);
  document.addEventListener("officetemplates:changed", function () {
    renderBar();
    if (page && !editingId && page.list.offsetParent) paintPage(); // the tab is open
  });

  return {
    placeholders: placeholders,
    closest: closest,
    afterMergeLoad: afterMergeLoad,
    afterMergeClear: afterMergeClear,
    renderBar: renderBar,
    showWindow: openWindow,
    saveDialog: saveDialog,
    createTemplate: createTemplate,
    fillDialog: fillDialog,
    mount: mount,
    show: showPage,
  };
})();
