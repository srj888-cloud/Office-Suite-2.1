/* Office Suite — shared code used by Letter Generator, Notice and Proceedings.

   UPDATING: the pages load the files in common/ with a version stamp
   (e.g. common/office-core.js?v=20261119). After changing any file in
   common/ or an app page (index.html opens the apps with it), raise that number in index.html, Letter Generator.html,
   Notice.html and Proceedings.html, so browsers fetch the new copy
   instead of an old cached one.
   Loaded with a plain <script src> (not a module) so the apps still work when
   opened straight from disk (file://). Everything here is global, exactly as it
   was when each app held its own copy. Variables such as lastFocusedField,
   showToast and renderMergeTable are still defined by each app; they are only
   looked up when a function runs, so load order is not a problem.
*/

/* ══════════════════════════════════════
   Messages (toast at the bottom right)
   ══════════════════════════════════════
   showToast(message)           green, 3 seconds
   showToast(message, "error")  red, 6 seconds
   Without a type, a message worded as a problem ("Error...", "Could not...",
   "Cannot...", "...failed", "...required", "Please...") is shown as an error.
   Click the message to close it early. Used by all three apps instead of
   alert boxes; confirm boxes are still used where a yes/no answer is needed. */
var toastTimer = null;

function looksLikeError(message) {
  return /^\s*(❌\s*)?(error|could not|cannot|invalid|failed|copy failed|please)\b|\b(failed|required|must have|not found|is blank)\b|\bfirst,/i.test(
    String(message),
  );
}

function showToast(message, type) {
  type = type || (looksLikeError(message) ? "error" : "success");
  var toast = document.getElementById("toast");
  if (!toast) {
    toast = document.createElement("div");
    toast.id = "toast";
    toast.innerHTML = '<span id="toastMessage"></span>';
    document.body.appendChild(toast);
  }
  toast.onclick = function () {
    toast.classList.remove("show");
  };
  toast.className = "toast " + type;
  void toast.offsetWidth; // restart the slide-in for a new message
  document.getElementById("toastMessage").textContent = message;
  toast.classList.add("show");
  clearTimeout(toastTimer);
  toastTimer = setTimeout(
    function () {
      toast.classList.remove("show");
    },
    type === "error" ? 6000 : 3000,
  );
}

/* ══════════════════════════════════════
   Dates
   ══════════════════════════════════════ */

function todayFormatted() {
  var d = new Date();
  return (
    String(d.getDate()).padStart(2, "0") +
    "/" +
    String(d.getMonth() + 1).padStart(2, "0") +
    "/" +
    d.getFullYear()
  );
}


/* ══════════════════════════════════════
   Office profile (read from URL parameter or browser storage)
   ══════════════════════════════════════ */

// The profile with the details of the officer chosen for this draft.
function getOfficeProfile() {
  var p = storedOfficeProfile();
  return p && chosenOfficer ? profileOfOfficer(p, chosenOfficer) : p;
}

function storedOfficeProfile() {
  // 1. Try URL parameter (passed by index.html — works reliably with file:// protocol)
  try {
    var params = new URLSearchParams(window.location.search);
    var encoded = params.get("profile");
    if (encoded) {
      return JSON.parse(decodeURIComponent(escape(atob(encoded))));
    }
  } catch (e) {}
  // 2. Fall back to localStorage
  try {
    var raw = localStorage.getItem("officeProfile");
    return raw ? JSON.parse(raw) : null;
  } catch (e) {
    return null;
  }
}

/* ══════════════════════════════════════
   Approving officer
   ══════════════════════════════════════
   The office head's details are the profile's own fields. Other officers who
   approve drafts are in profile.officers (Settings → Office Profile), each
   { id, approverName, designation, proceedingsTitle, fromAddress } and the
   same with "En". A draft keeps the officer chosen for it (officer, null for
   the office head) and whether the name is printed (showOfficerName). The box
   is drawn where the page has its hidden #principalName field. */
var chosenOfficer = null; // null = the office head
var printOfficerName = null; // null = not set yet: the profile's choice
var OFFICER_KEYS = ["approverName", "designation", "proceedingsTitle", "fromAddress"];

function isRtiPage() {
  return /[?&]mode=rti(&|$)/.test(location.search);
}

// read from the browser's storage: they are not in the address of the page,
// which would get too long
function otherOfficers() {
  if (isRtiPage()) return []; // the S.P.I.O. signs
  try {
    var p = JSON.parse(localStorage.getItem("officeProfile") || "null");
    return p && Array.isArray(p.officers) ? p.officers.filter(Boolean) : [];
  } catch (e) {
    return [];
  }
}

function profileOfOfficer(p, o) {
  var out = Object.assign({}, p);
  delete out.principalName;
  delete out.principalNameEn;
  OFFICER_KEYS.forEach(function (k) {
    // an empty From Address or Proceedings Title is the office head's
    if ((k === "proceedingsTitle" || k === "fromAddress") && !o[k] && !o[k + "En"]) return;
    out[k] = o[k] || "";
    out[k + "En"] = o[k + "En"] || "";
  });
  return out;
}

// the chosen officer has a Proceedings Title of their own
function officerHasTitle() {
  return !!(chosenOfficer && (chosenOfficer.proceedingsTitle || chosenOfficer.proceedingsTitleEn));
}

function setOfficer(o) {
  chosenOfficer = o || null;
  // nothing of the officer before stays behind
  document.getElementById("principalName").value = "";
  labels.ml.principal = "";
  labels.en.principal = "";
  loadOfficeProfile();
}

// for the draft's data
function draftOfficer() {
  return chosenOfficer ? Object.assign({}, chosenOfficer) : null;
}

function officerNamePrinted() {
  if (printOfficerName === null) {
    var p = storedOfficeProfile();
    printOfficerName = !(p && p.hideOfficerName);
  }
  return printOfficerName;
}

// Called before a draft, template or file fills the form.
function useDraftOfficer(d) {
  var o = isRtiPage() ? null : d.officer || null;
  if (o) {
    // today's details if the officer is still in the profile, else those kept
    // in the draft
    o =
      otherOfficers().filter(function (x) {
        return x.id === o.id;
      })[0] || o;
  }
  if (o || chosenOfficer) setOfficer(o);
  if (typeof d.showOfficerName === "boolean") printOfficerName = d.showOfficerName;
  // older drafts print the name as before; a new draft from an older template
  // follows the profile
  else printOfficerName = /[?&]template=/.test(location.search) ? null : true;
  drawOfficerBox();
}

// the officer's name above the designation, or nothing
function signatureNameHtml(name, style) {
  if (!name || !officerNamePrinted()) return "";
  return "<div" + (style ? ' style="' + style + '"' : "") + ">" + name + "</div>";
}

function drawOfficerBox() {
  var at = document.getElementById("principalName");
  if (!at) return;
  var box = document.getElementById("officerBox");
  if (!box) {
    box = document.createElement("div");
    box.id = "officerBox";
    box.className = "form-group officer-box";
    at.parentNode.insertBefore(box, at.nextSibling);
  }
  var list = otherOfficers();
  // an officer no longer in the profile stays in the list for this draft
  if (
    chosenOfficer &&
    !list.some(function (o) {
      return o.id === chosenOfficer.id;
    })
  )
    list = list.concat(chosenOfficer);
  var head = storedOfficeProfile() || {};
  function nameOf(o) {
    return (
      [o.approverName || o.principalName || o.approverNameEn || o.principalNameEn, o.designation || o.designationEn]
        .filter(Boolean)
        .join(", ")
        .replace(/\s*\n\s*/g, ", ") || "Office head"
    );
  }
  box.innerHTML =
    (list.length
      ? '<label for="officerSelect">Approving officer:</label><select id="officerSelect"><option value="">' +
        escapeHtml(nameOf(head)) +
        "</option>" +
        list
          .map(function (o) {
            return '<option value="' + escapeHtml(o.id) + '">' + escapeHtml(nameOf(o)) + "</option>";
          })
          .join("") +
        "</select>"
      : "") +
    '<label class="officer-name"><input type="checkbox" id="officerNameOn"> Print the officer\'s name above the designation</label>' +
    "<small>Untick it when the name comes with the digital signature in eOffice.</small>" +
    '<small class="officer-note" id="officerNote" role="status"></small>';
  var tick = document.getElementById("officerNameOn");
  tick.checked = officerNamePrinted();
  tick.onchange = function () {
    printOfficerName = tick.checked;
    APP.refreshPreview();
  };
  var note = document.getElementById("officerNote");
  if (APP.key === "proceedings" && officerHasTitle()) {
    var mode = localStorage.getItem("headerMode_proceedings");
    if (headerImage("officeHeaderProc") && (!mode || mode === "header"))
      note.textContent =
        "The header image has the office head's title, so this draft shows the title of this officer as text.";
  }
  var sel = document.getElementById("officerSelect");
  if (!sel) return;
  sel.value = chosenOfficer ? chosenOfficer.id : "";
  sel.onchange = function () {
    var from = document.getElementById("fromAddress");
    var typed = from ? from.value : "";
    // a From address typed in by hand is kept
    var known = [head].concat(list).reduce(function (all, o) {
      return all.concat(o.fromAddress || "", o.fromAddressEn || "");
    }, [""]);
    var keep = from && known.indexOf(typed.trim()) === -1;
    setOfficer(
      list.filter(function (o) {
        return o.id === sel.value;
      })[0],
    );
    if (keep) {
      from.value = typed;
      showToast("The From address was changed by hand, so it is kept. Check it.");
    }
    drawOfficerBox();
    document.getElementById("officerSelect").focus();
    APP.refreshPreview();
  };
}

window.addEventListener("load", function () {
  if (typeof APP !== "undefined") drawOfficerBox();
});

/* ══════════════════════════════════════
   Preview zoom and fullscreen
   ══════════════════════════════════════ */

var previewZoom = 0.75;

function applyZoom() {
  document.querySelectorAll(".page-container").forEach(function (el) {
    el.style.zoom = previewZoom;
  });
  var el = document.getElementById("zoomLevel");
  if (el) el.textContent = Math.round(previewZoom * 100) + "%";
}

function zoomIn() {
  if (previewZoom < 2.0) {
    previewZoom = Math.round((previewZoom + 0.1) * 10) / 10;
    applyZoom();
  }
}

function zoomOut() {
  if (previewZoom > 0.3) {
    previewZoom = Math.round((previewZoom - 0.1) * 10) / 10;
    applyZoom();
  }
}

function zoomReset() {
  previewZoom = 0.75;
  applyZoom();
}

function toggleFullscreen() {
  var panel = document.getElementById("previewPanel");
  if (!document.fullscreenElement) {
    panel.requestFullscreen && panel.requestFullscreen();
  } else {
    document.exitFullscreen && document.exitFullscreen();
  }
}

function toggleFormFullscreen() {
  var panel = document.getElementById("formPanel");
  if (!document.fullscreenElement) {
    panel.requestFullscreen && panel.requestFullscreen();
  } else {
    document.exitFullscreen && document.exitFullscreen();
  }
}


/* ══════════════════════════════════════
   Form helpers
   ══════════════════════════════════════ */

function autoExpand(el) {
  el.style.height = "auto";
  el.style.height = el.scrollHeight + "px";
}

function closeModal() {
  document.getElementById("modal").style.display = "none";
}

function insertDataSheetValue(text) {
  insertValueAtCursor(lastFocusedField, text);
}


/* ══════════════════════════════════════
   Mail merge (shared state and row navigation)
   ══════════════════════════════════════ */

// source: {wb, wbName, sheet} when the rows come from a saved data sheet
// (common/datasheets.js), null for an uploaded CSV / Excel file.
// filter: the text in the Search rows box.
var mergeState = { headers: [], rows: [], currentIndex: -1, source: null, filter: "" };

function mergeSubstitute(text) {
  if (mergeState.currentIndex < 0 || !mergeState.rows.length) return text;
  var row = mergeState.rows[mergeState.currentIndex];
  mergeState.headers.forEach(function (h) {
    var re = new RegExp(
      "\\{" + h.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") + "\\}",
      "gi",
    );
    text = text.replace(re, row[h] || "");
  });
  return text;
}

function escMerge(s) {
  return String(s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function updateMergeIndicator() {
  var el = document.getElementById("mergeRowIndicator");
  if (!el) return;
  el.textContent =
    mergeState.currentIndex < 0
      ? "Showing template"
      : "Row " +
        (mergeState.currentIndex + 1) +
        " of " +
        mergeState.rows.length;
}

// does a row match the Search rows box?
function mergeRowMatches(row) {
  var f = String(mergeState.filter || "").toLowerCase().trim();
  if (!f) return true;
  return mergeState.headers.some(function (h) {
    return String(row[h] || "").toLowerCase().indexOf(f) !== -1;
  });
}

// the row indexes shown (all, or those matching the search)
function mergeVisible() {
  var out = [];
  mergeState.rows.forEach(function (row, i) {
    if (mergeRowMatches(row)) out.push(i);
  });
  return out;
}

function nextMergeRow() {
  var vis = mergeVisible();
  if (!vis.length) return;
  for (var i = 0; i < vis.length; i++) {
    if (vis[i] > mergeState.currentIndex) return applyMergeRow(vis[i]);
  }
  applyMergeRow(vis[0]);
}

function prevMergeRow() {
  var vis = mergeVisible();
  if (!vis.length) return;
  for (var i = vis.length - 1; i >= 0; i--) {
    if (vis[i] < mergeState.currentIndex) return applyMergeRow(vis[i]);
  }
  applyMergeRow(vis[vis.length - 1]);
}


/* ══════════════════════════════════════
   Saved-address picker
   ══════════════════════════════════════ */

/* ── Saved-address picker (tick boxes) ──
   Same code in Letter, Notice and Proceedings. Lists the saved
   addresses (shared browser storage: ml_addresses for To,
   ml_copy_addresses for Copy To) with tick boxes. Addresses already
   in the form start ticked. On Apply, newly ticked ones fill empty
   rows or new rows, and unticked ones are removed (the first row is
   only emptied, since it holds the "+" button). Each app passes its
   own container and add-row function; see pickAddresses(). */
var AddressPicker = (function () {
  var root = null;
  var state = null;

  function readList(key) {
    try {
      var list = JSON.parse(localStorage.getItem(key));
      return Array.isArray(list) ? list : [];
    } catch (e) {
      return [];
    }
  }

  function norm(s) {
    return String(s == null ? "" : s)
      .replace(/\r\n?/g, "\n")
      .trim();
  }

  function esc(s) {
    return String(s == null ? "" : s)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function rowsOf(container) {
    return Array.prototype.filter.call(container.children, function (r) {
      return !!r.querySelector("textarea");
    });
  }

  function textOf(row) {
    return norm(row.querySelector("textarea").value);
  }

  function build() {
    root = document.createElement("div");
    root.className = "ap-overlay";
    root.innerHTML =
      '<div class="ap-dialog" role="dialog" aria-modal="true" aria-labelledby="apTitle">' +
      '<div class="ap-head"><h3 id="apTitle"></h3>' +
      '<button type="button" class="ap-x" title="Close" aria-label="Close">&times;</button></div>' +
      '<input type="search" class="ap-search" placeholder="Search saved addresses..." aria-label="Search saved addresses" />' +
      '<div class="ap-list" role="group" aria-labelledby="apTitle"></div>' +
      '<div class="ap-foot"><span class="ap-count" role="status"></span>' +
      '<button type="button" class="ap-btn ap-cancel">Cancel</button>' +
      '<button type="button" class="ap-btn ap-apply">Apply</button></div>' +
      "</div>";
    document.body.appendChild(root);
    root.addEventListener("click", function (e) {
      if (e.target === root) close();
    });
    root.querySelector(".ap-x").onclick = close;
    root.querySelector(".ap-cancel").onclick = close;
    root.querySelector(".ap-apply").onclick = apply;
    root.querySelector(".ap-search").oninput = filter;
    root.querySelector(".ap-list").onchange = updateCount;
    root.addEventListener("keydown", function (e) {
      if (e.key === "Escape") close();
    });
  }

  function boxes() {
    return Array.prototype.slice.call(
      root.querySelectorAll('.ap-list input[type="checkbox"]'),
    );
  }

  function updateCount() {
    var n = boxes().filter(function (b) {
      return b.checked;
    }).length;
    root.querySelector(".ap-count").textContent = state.items.length
      ? n + " selected"
      : "";
  }

  function filter() {
    var q = norm(root.querySelector(".ap-search").value).toLowerCase();
    root.querySelectorAll(".ap-item").forEach(function (el) {
      el.hidden = !!q && el.textContent.toLowerCase().indexOf(q) === -1;
    });
  }

  function open(cfg) {
    if (!root) build();
    state = cfg;
    state.items = readList(cfg.storageKey);
    var present = rowsOf(cfg.container).map(textOf);
    state.initial = {};
    var html = "";
    state.items.forEach(function (item, i) {
      var on = present.indexOf(norm(item.address)) !== -1;
      if (on) state.initial[i] = true;
      html +=
        '<label class="ap-item"><input type="checkbox" value="' +
        i +
        '"' +
        (on ? " checked" : "") +
        " /><span><strong>" +
        esc(item.title) +
        '</strong><span class="ap-addr">' +
        esc(item.address) +
        "</span></span></label>";
    });
    if (!html) {
      html =
        '<p class="ap-empty">No saved addresses yet. Use the ⚙️ button next to the heading to save some.</p>';
    }
    root.querySelector("#apTitle").textContent = cfg.title;
    root.querySelector(".ap-list").innerHTML = html;
    var search = root.querySelector(".ap-search");
    search.value = "";
    search.hidden = state.items.length < 6;
    root.querySelector(".ap-apply").disabled = !state.items.length;
    updateCount();
    root.classList.add("open");
    (search.hidden
      ? root.querySelector(".ap-list input") || root.querySelector(".ap-x")
      : search
    ).focus();
  }

  function close() {
    if (root) root.classList.remove("open");
  }

  function clearOrRemove(row, container) {
    if (rowsOf(container)[0] === row) {
      row.querySelector("textarea").value = "";
      var sel = row.querySelector("select");
      if (sel) sel.value = "";
      if (typeof autoExpand === "function")
        autoExpand(row.querySelector("textarea"));
    } else {
      row.remove();
    }
  }

  function fill(row, item) {
    var text = row.querySelector("textarea");
    text.value = item.address;
    var sel = row.querySelector("select");
    if (sel) {
      var match = Array.prototype.find.call(sel.options, function (o) {
        return o.value !== "" && o.textContent === item.title;
      });
      sel.value = match ? match.value : "";
    }
    if (typeof autoExpand === "function") autoExpand(text);
  }

  function apply() {
    var cfg = state;
    var c = cfg.container;
    var checked = {};
    boxes().forEach(function (b) {
      if (b.checked) checked[b.value] = true;
    });
    var added = 0;
    var removed = 0;

    // Unticked: take out the rows that hold exactly that address.
    Object.keys(cfg.initial).forEach(function (i) {
      if (checked[i]) return;
      var addr = norm(cfg.items[i].address);
      rowsOf(c).forEach(function (row) {
        if (textOf(row) === addr) {
          clearOrRemove(row, c);
          removed++;
        }
      });
    });

    // Ticked: fill an empty row, or add one.
    Object.keys(checked).forEach(function (i) {
      var item = cfg.items[i];
      var addr = norm(item.address);
      var rows = rowsOf(c);
      if (rows.some(function (r) { return textOf(r) === addr; })) return;
      var target = rows.filter(function (r) { return !textOf(r); })[0];
      if (!target) {
        cfg.addRow();
        rows = rowsOf(c);
        target = rows[rows.length - 1];
      }
      if (!target) return;
      fill(target, item);
      added++;
    });

    close();
    cfg.refresh();
    if (cfg.toast && (added || removed)) {
      var parts = [];
      if (added) parts.push(added + " added");
      if (removed) parts.push(removed + " removed");
      cfg.toast("Addresses: " + parts.join(", "));
    }
  }

  return { open: open, close: close };
})();

/* ════════════════════════════════════════════════════════════════
   Functions below were the same in substance in all three apps but
   differed in small app-specific details. Those details now come from
   the APP settings object that each app defines at the top of its own
   script (preview element, how to refresh the preview, how to show a
   message, where data sheets are kept).
   ════════════════════════════════════════════════════════════════ */

/* ══════════════════════════════════════
   Text formatting and numbering
   ══════════════════════════════════════ */

function applyInlineFormatting(text) {
  // Combined bold+underline, either nesting order, then standalone
  text = text.replace(/\*\*__(.+?)__\*\*/g, "<b><u>$1</u></b>");
  text = text.replace(/__\*\*(.+?)\*\*__/g, "<b><u>$1</u></b>");
  text = text.replace(/\*\*(.+?)\*\*/g, "<b>$1</b>");
  text = text.replace(/__(.+?)__/g, "<u>$1</u>");
  return text;
}

function toLowerLetter(num) {
  var n = num;
  var result = "";
  while (n > 0) {
    var rem = (n - 1) % 26;
    result = String.fromCharCode(97 + rem) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result || "a";
}

function toRomanLower(num) {
  var map = [
    [10, "x"],
    [9, "ix"],
    [5, "v"],
    [4, "iv"],
    [1, "i"],
  ];
  var n = num;
  var result = "";
  for (var m = 0; m < map.length; m++) {
    while (n >= map[m][0]) {
      result += map[m][1];
      n -= map[m][0];
    }
  }
  return result || "i";
}

function insertValueAtCursor(field, text) {
  if (
    !field ||
    !document.body.contains(field) ||
    (field.tagName !== "TEXTAREA" && field.tagName !== "INPUT")
  ) {
    showToast(
      "Click into a field first, then click a value to insert it.",
    );
    return;
  }

  var start = field.selectionStart != null ? field.selectionStart : field.value.length;
  var end = field.selectionEnd != null ? field.selectionEnd : field.value.length;
  var before = field.value.substring(0, start);
  var after = field.value.substring(end);

  field.value = before + text + after;
  var newPos = start + text.length;
  field.focus();
  field.setSelectionRange(newPos, newPos);

  var evt = new Event("input", { bubbles: true });
  field.dispatchEvent(evt);
}

/* ══════════════════════════════════════
   Collapsible sections and copy options
   ══════════════════════════════════════ */

function toggleSimpleSection(key) {
  var body = document.getElementById("body-" + key);
  var btn = document.getElementById("togglebtn-" + key);
  var companion = document.getElementById(key + "Label");
  if (!body) return;
  var isOpen = body.style.display !== "none";
  body.style.display = isOpen ? "none" : "block";
  if (companion) companion.style.display = isOpen ? "none" : "flex";
  if (btn) btn.textContent = isOpen ? "▼" : "▲";
}

function toggleAllCopyOptions(checked) {
  for (var i = 0; i < COPY_OPTION_CHECKBOX_IDS.length; i++) {
    var el = document.getElementById(COPY_OPTION_CHECKBOX_IDS[i]);
    if (el) el.checked = checked;
  }
}

function updateCopySelectAllState() {
  var total = 0;
  var checkedCount = 0;
  for (var i = 0; i < COPY_OPTION_CHECKBOX_IDS.length; i++) {
    var el = document.getElementById(COPY_OPTION_CHECKBOX_IDS[i]);
    if (!el) continue;
    total++;
    if (el.checked) checkedCount++;
  }
  var selectAllEl = document.getElementById("copySelectAll");
  if (!selectAllEl) return;
  selectAllEl.checked = checkedCount === total;
  selectAllEl.indeterminate = checkedCount > 0 && checkedCount < total;
}

/* ══════════════════════════════════════
   Popup dialog
   ══════════════════════════════════════ */

function showModal(title, content) {
  document.getElementById("modalTitle").textContent = title;
  document.getElementById("modalBody").innerHTML = content;
  document.getElementById("modal").style.display = "block";
}

/* ══════════════════════════════════════
   Header with logo
   ══════════════════════════════════════ */

// Up to two logos, set on the home page. Slot 1 keeps the old keys
// (officeLogo, officeLogoPos, officeLogoSize). Position "center" is above
// the text; "left" and "right" are beside it, on that side.
var LOGO_SLOTS = [
  { key: "officeLogo", def: "center" },
  { key: "officeLogo2", def: "right" },
];

// "ഭരണഭാഷ - മാതൃഭാഷ" (bold, in quotes) at the top left of every draft, when ticked on the
// home page (officeSloganOn = "1"). The text can be changed, or an image
// used instead.
var SLOGAN_DEFAULT = '"ഭരണഭാഷ - മാതൃഭാഷ"';
var SLOGAN_KEYS = [
  "officeSloganOn",
  "officeSloganText",
  "officeSloganImg",
  "officeSloganSize",
];

function officeSloganHtml() {
  if (localStorage.getItem("officeSloganOn") !== "1") return "";
  var img = localStorage.getItem("officeSloganImg");
  var inner = img
    ? '<img src="' +
      img +
      '" style="height:' +
      (localStorage.getItem("officeSloganSize") || "40") +
      'px;max-width:300px;object-fit:contain;">'
    : escapeHtml(localStorage.getItem("officeSloganText") || SLOGAN_DEFAULT);
  return (
    '<div data-office-slogan="1" style="text-align:left;font-size:11pt;font-weight:bold;line-height:1.2;margin-bottom:6px;font-family:mandaram, \'Noto Sans Malayalam\', \'Malayalam Sangam MN\', serif;">' +
    inner +
    "</div>"
  );
}

function officeLogos() {
  var out = [];
  LOGO_SLOTS.forEach(function (s) {
    var src = localStorage.getItem(s.key);
    if (!src) return;
    var pos = localStorage.getItem(s.key + "Pos") || s.def;
    if (pos !== "left" && pos !== "right") pos = "center";
    out.push({
      src: src,
      pos: pos,
      size: localStorage.getItem(s.key + "Size") || "115",
    });
  });
  return out;
}

// The header image for the draft's language: key is the Malayalam one, key +
// "En" the English. With only one uploaded, it is used for both.
function headerImage(key) {
  var ml = localStorage.getItem(key);
  var en = localStorage.getItem(key + "En");
  return currentLang === "en" ? en || ml : ml || en;
}

// The ഭരണഭാഷ line, if ticked, on top of a header that does not already
// have it (text only, header image, no logo).
function withOfficeSlogan(headerHtml) {
  // A header image is the whole header: it already has the line if wanted.
  return headerHtml.indexOf("data-office-slogan") !== -1 ||
    headerHtml.indexOf("data-header-image") !== -1
    ? headerHtml
    : officeSloganHtml() + headerHtml;
}

// Logos (and the ഭരണഭാഷ line) share one row at the top: left, centre and
// right. The office name and address come below the row.
function buildHeaderWithLogo(textContent, mb, textAlign, ignoreMode) {
  var plain =
    '<div style="text-align:' +
    textAlign +
    ";margin-bottom:" +
    mb +
    ';">' +
    textContent +
    "</div>";
  if (!ignoreMode && localStorage.getItem("headerMode_" + APP.key) === "none")
    return plain;
  var logos = officeLogos();
  if (!logos.length) return plain;
  function imgs(pos) {
    return logos
      .filter(function (l) {
        return l.pos === pos;
      })
      .map(function (l) {
        return (
          '<img src="' +
          l.src +
          '" style="height:' +
          l.size +
          'px;max-width:400px;object-fit:contain;">'
        );
      })
      .join("&nbsp;&nbsp;");
  }
  var slogan = officeSloganHtml();
  var left = imgs("left");
  var center = imgs("center");
  var right = imgs("right");
  var row;
  if (!left && !right && !slogan) {
    row = '<div style="text-align:center;">' + center + "</div>";
  } else {
    var cell = function (html, align, width) {
      return (
        '<td style="border:none;padding:0;vertical-align:middle;width:' +
        width +
        ";text-align:" +
        align +
        ';">' +
        (html || "&nbsp;") +
        "</td>"
      );
    };
    row =
      '<table style="width:100%;border-collapse:collapse;table-layout:fixed;margin:0;padding:0;"><tr>' +
      cell(slogan + left, "left", "33%") +
      cell(center, "center", "34%") +
      cell(right, "right", "33%") +
      "</tr></table>";
  }
  return (
    '<div style="margin-bottom:' +
    mb +
    ';">' +
    row +
    '<div style="text-align:' +
    textAlign +
    ';margin-top:8px;">' +
    textContent +
    "</div></div>"
  );
}

/* ══════════════════════════════════════
   Preview mode (document / data sheet) and printing
   ══════════════════════════════════════ */

function setPreviewMode(mode) {
  var letterBtn = document.getElementById("previewModeLetterBtn");
  var dataBtn = document.getElementById("previewModeDataBtn");
  var letterEl = document.querySelector(APP.previewSelector);
  var dataEl = document.getElementById("dataSheetPanel");

  var activeStyle = "background: var(--primary, #2c3e50); color: white;";
  var inactiveStyle = "background: white; color: #333;";

  if (mode === "data") {
    letterEl.style.display = "none";
    dataEl.style.display = "block";
    letterBtn.style.cssText = letterBtn.style.cssText.replace(
      /background:[^;]*;\s*color:[^;]*;/,
      inactiveStyle,
    );
    dataBtn.style.cssText = dataBtn.style.cssText.replace(
      /background:[^;]*;\s*color:[^;]*;/,
      activeStyle,
    );
  } else {
    letterEl.style.display = "";
    dataEl.style.display = "none";
    letterBtn.style.cssText = letterBtn.style.cssText.replace(
      /background:[^;]*;\s*color:[^;]*;/,
      activeStyle,
    );
    dataBtn.style.cssText = dataBtn.style.cssText.replace(
      /background:[^;]*;\s*color:[^;]*;/,
      inactiveStyle,
    );
  }
}

function printPreview() {
  var content;
  if (APP.getPrintHTML) {
    content = APP.getPrintHTML();
  } else {
    var preview = document.getElementById(APP.previewId);
    content = preview ? preview.innerHTML : "";
  }
  if (!content.trim()) {
    showToast("Nothing to print.", "error");
    return;
  }
  // Clone and strip zoom
  var tmp = document.createElement("div");
  tmp.innerHTML = content;
  tmp.querySelectorAll(".page-container").forEach(function (el) {
    el.style.zoom = "";
  });
  var font = labels[currentLang].font;
  var win = window.open("", "_blank");
  win.document.write(
    '<!DOCTYPE html><html><head><meta charset="UTF-8"><title>Print</title><style>' +
      "* { margin: 0; padding: 0; box-sizing: border-box; }" +
      "body { font-family: " +
      font +
      "; background: white; }" +
      ".page-container { width: 100%; box-shadow: none; margin: 0; padding: 0; }" +
      "@page { size: A4; margin: 15mm 20mm; }" +
      "table { border-collapse: collapse; }" +
      (APP.printExtraCss ? APP.printExtraCss(font) : "") +
      ".draft-separator { border: none !important; background: none !important; color: transparent !important; font-size: 0 !important; padding: 0 !important; margin: 0 !important; height: 0 !important; overflow: hidden !important; }" +
      "</style></head><body>" +
      tmp.innerHTML +
      "</body></html>",
  );
  win.document.close();
  win.onload = function () {
    win.focus();
    win.print();
    win.close();
  };
}

/* ══════════════════════════════════════
   Mail merge (upload, parse, table, drafts)
   ══════════════════════════════════════ */

function toggleMailMergeControls() {
  var controls = document.getElementById("mailMergeControls");
  if (!controls) return;
  controls.style.display =
    controls.style.display === "none" ? "flex" : "none";
}

function handleMergeUpload(event) {
  var file = event.target.files[0];
  if (!file) return;
  var ext = file.name.split(".").pop().toLowerCase();
  if (ext === "csv") {
    var reader = new FileReader();
    reader.onload = function (e) {
      parseMergeCSV(e.target.result);
    };
    reader.readAsText(file);
  } else {
    var reader = new FileReader();
    reader.onload = function (e) {
      try {
        var wb = XLSX.read(new Uint8Array(e.target.result), {
          type: "array",
        });
        var ws = wb.Sheets[wb.SheetNames[0]];
        var raw = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
        if (raw.length < 2) {
          showToast(
            "Table needs at least a header row and one data row.",
            "error",
          );
          return;
        }
        processMergeData(raw);
      } catch (err) {
        showToast("Could not read file.", "error");
      }
    };
    reader.readAsArrayBuffer(file);
  }
  event.target.value = "";
}

function parseMergeCSV(text) {
  // Full character-by-character parser that preserves newlines inside quoted fields
  var raw = [],
    row = [],
    field = "",
    inQuote = false;
  for (var i = 0; i < text.length; i++) {
    var c = text[i],
      next = i + 1 < text.length ? text[i + 1] : "";
    if (inQuote) {
      if (c === '"' && next === '"') {
        field += '"';
        i++;
      } // escaped quote
      else if (c === '"') {
        inQuote = false;
      } // closing quote
      else {
        field += c;
      } // preserve \n inside quotes
    } else {
      if (c === '"') {
        inQuote = true;
      } else if (c === ",") {
        row.push(field);
        field = "";
      } else if (c === "\r" && next === "\n") {
        // CRLF
        row.push(field);
        if (
          row.some(function (v) {
            return v.trim();
          })
        )
          raw.push(row);
        row = [];
        field = "";
        i++;
      } else if (c === "\n" || c === "\r") {
        // LF or CR
        row.push(field);
        if (
          row.some(function (v) {
            return v.trim();
          })
        )
          raw.push(row);
        row = [];
        field = "";
      } else {
        field += c;
      }
    }
  }
  // flush last field/row
  row.push(field);
  if (
    row.some(function (v) {
      return v.trim();
    })
  )
    raw.push(row);
  if (raw.length < 2) {
    showToast("Table needs at least a header row and one data row.", "error");
    return;
  }
  processMergeData(raw);
}

function processMergeData(raw) {
  var headers = raw[0]
    .map(function (h) {
      return String(h).trim();
    })
    .filter(Boolean);
  var rows = [];
  for (var i = 1; i < raw.length; i++) {
    var anyVal = false;
    for (var j = 0; j < headers.length; j++) {
      if (String(raw[i][j] || "").trim()) {
        anyVal = true;
        break;
      }
    }
    if (!anyVal) continue;
    var rowObj = {};
    headers.forEach(function (h, idx) {
      var _v = String(
        raw[i][idx] !== undefined ? raw[i][idx] : "",
      ).replace(/\\n/g, "\n");
      if (
        _v.charAt(0) === '"' &&
        _v.charAt(_v.length - 1) === '"' &&
        _v.length >= 2
      )
        _v = _v.slice(1, -1);
      rowObj[h] = _v;
    });
    rows.push(rowObj);
  }
  if (!rows.length) {
    showToast("No data rows found.", "error");
    return;
  }
  loadMergeRows(headers, rows, null);
}

// Put rows in the Mail Merge panel. source: {wb, wbName, sheet} for a saved
// data sheet (datasheets.js), null for an uploaded file.
function loadMergeRows(headers, rows, source) {
  mergeState.headers = headers;
  mergeState.rows = rows;
  mergeState.currentIndex = -1;
  mergeState.source = source || null;
  mergeState.filter = "";
  showMergePanel();
  showToast(
    "Loaded " +
      rows.length +
      " row(s)" +
      (source ? " from " + source.wbName + " › " + source.sheet : "") +
      " with columns: " +
      headers.join(", "),
  );
  // placeholder check (templates.js)
  if (window.OfficeTemplates) OfficeTemplates.afterMergeLoad();
  document.dispatchEvent(new CustomEvent("officemerge:loaded", { detail: { source: mergeState.source } }));
}

function showMergePanel() {
  document.getElementById("mergePanel").style.display = "block";
  document.getElementById("mergeClearBtn").style.display = "inline-block";
  document.getElementById("allDraftsBtn").style.display = "inline-block";
  addMergeSearch();
  document.getElementById("mergeSearchInput").value = mergeState.filter || "";
  updateMergeIndicator();
  renderMergeTable();
}

// the Search rows box above the rows
function addMergeSearch() {
  if (document.getElementById("mergeSearch")) return;
  var table = document.getElementById("mergeTableContainer");
  if (!table) return;
  var box = document.createElement("div");
  box.id = "mergeSearch";
  box.className = "merge-search";
  box.style.cssText = "display:flex;align-items:center;gap:8px;margin:6px 0";
  box.innerHTML =
    '<input type="search" id="mergeSearchInput" placeholder="Search rows" aria-label="Search the rows" ' +
    'style="flex:0 1 220px;padding:4px 8px;border:1px solid #ccd6dd;border-radius:6px;font:inherit;font-size:0.8rem">' +
    '<small id="mergeSearchCount" style="color:#7f8c8d;font-size:0.75rem"></small>';
  table.parentNode.insertBefore(box, table);
  document.getElementById("mergeSearchInput").addEventListener("input", function () {
    mergeState.filter = this.value;
    renderMergeTable();
  });
}

function renderMergeTable() {
  var container = document.getElementById("mergeTableContainer");
  if (!container || !mergeState.headers.length) return;
  var html = "<table><thead>";
  // Placeholder row
  html += '<tr class="merge-placeholder-row">';
  mergeState.headers.forEach(function (h) {
    html +=
      '<td><button type="button" class="ph-copy" data-ph="' +
      escMerge(h) +
      '" title="Click to copy, then paste it into your ' +
      APP.mergeFieldsLabel +
      '">' +
      escMerge("{" + h + "}") +
      "</button></td>";
  });
  html += "</tr>";
  // Header row
  html += '<tr class="merge-header-row">';
  mergeState.headers.forEach(function (h) {
    html += "<td>" + escMerge(h) + "</td>";
  });
  html += "</tr></thead><tbody>";
  // Data rows (those matching the Search rows box)
  var shown = 0;
  mergeState.rows.forEach(function (row, index) {
    if (!mergeRowMatches(row)) return;
    shown++;
    var active = index === mergeState.currentIndex;
    html +=
      '<tr class="merge-data-row' +
      (active ? " active" : "") +
      '" onclick="applyMergeRow(' +
      index +
      ')">';
    mergeState.headers.forEach(function (h) {
      var val = row[h] || "";
      html += "<td>" + escMerge(val) + "</td>";
    });
    html += "</tr>";
  });
  html += "</tbody></table>";
  var left = container.scrollLeft; // a wide table stays where it was scrolled to
  container.innerHTML = html;
  var count = document.getElementById("mergeSearchCount");
  if (count) {
    count.textContent = String(mergeState.filter || "").trim()
      ? shown + " of " + mergeState.rows.length + " rows"
      : mergeState.rows.length + " rows";
  }
  if (mergeState.currentIndex >= 0) {
    var activeRow = container.querySelector("tr.active");
    if (activeRow) activeRow.scrollIntoView({ block: "nearest" });
  }
  container.scrollLeft = left;
}

/* A click on a {placeholder} (any button with data-ph) copies it. The cursor
   stays in the field being typed in, so Ctrl+V puts it there at once. */
document.addEventListener("mousedown", function (e) {
  if (e.target.closest && e.target.closest("[data-ph]")) e.preventDefault();
});
document.addEventListener("click", function (e) {
  var b = e.target.closest && e.target.closest("[data-ph]");
  if (!b) return;
  var text = "{" + b.getAttribute("data-ph") + "}";
  var at = document.activeElement;
  var typing = !!at && /^(TEXTAREA|INPUT)$/.test(at.tagName);
  copyPlainText(text).then(function (ok) {
    if (ok) {
      showToast("Copied " + text + (typing ? ". Press Ctrl+V to paste it at the cursor." : ". Click where it should go and press Ctrl+V."));
    } else showToast("Could not copy " + text + ". Type it in the field instead.", "error");
  });
});

function copyPlainText(text) {
  function old() {
    var at = document.activeElement;
    var t = document.createElement("textarea");
    t.value = text;
    t.style.cssText = "position:fixed;top:0;left:-9999px";
    document.body.appendChild(t);
    t.select();
    var ok = false;
    try {
      ok = document.execCommand("copy");
    } catch (e) {}
    t.remove();
    if (at && at.focus) at.focus({ preventScroll: true });
    return ok;
  }
  if (!navigator.clipboard || !navigator.clipboard.writeText) return Promise.resolve(old());
  return navigator.clipboard.writeText(text).then(function () {
    return true;
  }, old);
}

function applyMergeRow(index) {
  mergeState.currentIndex = index;
  updateMergeIndicator();
  renderMergeTable();
  APP.refreshPreview();
}

function clearMergeData() {
  mergeState.headers = [];
  mergeState.rows = [];
  mergeState.currentIndex = -1;
  mergeState.source = null;
  mergeState.filter = "";
  document.dispatchEvent(new Event("officemerge:cleared"));
  document.getElementById("mergePanel").style.display = "none";
  document.getElementById("mergeClearBtn").style.display = "none";
  document.getElementById("allDraftsBtn").style.display = "none";
  if (window.OfficeTemplates) OfficeTemplates.afterMergeClear();
  APP.refreshPreview();
}

function generateAllDrafts() {
  if (!mergeState.rows.length) return;
  var preview = document.getElementById(APP.previewId);
  var savedIndex = mergeState.currentIndex;
  var parts = [];
  for (var i = 0; i < mergeState.rows.length; i++) {
    mergeState.currentIndex = i;
    APP.refreshPreview();
    var separator =
      i > 0
        ? '<div class="draft-separator" style="page-break-before:always;margin:30px 0 20px;border-top:2px dashed #bbb;text-align:center;padding-top:10px;color:#999;font-size:11px;">— Draft ' +
          (i + 1) +
          " of " +
          mergeState.rows.length +
          " —</div>"
        : "";
    parts.push(separator + preview.innerHTML);
  }
  mergeState.currentIndex = savedIndex;
  updateMergeIndicator();
  preview.innerHTML = parts.join("");
  applyZoom();
}

/* ══════════════════════════════════════
   Data sheet (Excel/CSV shown beside the preview)
   ══════════════════════════════════════ */

function handleDataSheetUpload(files) {
  if (!files || !files.length) return;
  var file = files[0];
  var isCsv = /\.csv$/i.test(file.name);
  var reader = new FileReader();

  reader.onload = function (e) {
    try {
      var workbook;
      if (isCsv) {
        workbook = XLSX.read(e.target.result, { type: "string" });
      } else {
        var arr = new Uint8Array(e.target.result);
        workbook = XLSX.read(arr, { type: "array" });
      }

      var sheets = {};
      for (var s = 0; s < workbook.SheetNames.length; s++) {
        var sheetName = workbook.SheetNames[s];
        var ws = workbook.Sheets[sheetName];
        var rows = XLSX.utils.sheet_to_json(ws, {
          header: 1,
          defval: "",
          raw: false,
        });
        sheets[sheetName] = rows;
      }

      APP.setDataSheets(sheets);
      activeDataSheetName = workbook.SheetNames[0] || null;
      renderDataSheetTabs();
      setPreviewMode("data");
      showToast("Data sheet uploaded: " + file.name);
    } catch (err) {
      showToast("Error reading data sheet file", "error");
    }
  };

  if (isCsv) {
    reader.readAsText(file);
  } else {
    reader.readAsArrayBuffer(file);
  }
}

function renderDataSheetTabs() {
  var tabsEl = document.getElementById("dataSheetTabs");
  var sheetNames = Object.keys(APP.getDataSheets() || {});

  if (sheetNames.length === 0) {
    tabsEl.innerHTML = "";
    document.getElementById("dataSheetGrid").innerHTML =
      '<div style="color:#888; font-size:12px;">No data sheet uploaded yet.</div>';
    return;
  }

  if (!activeDataSheetName || sheetNames.indexOf(activeDataSheetName) === -1) {
    activeDataSheetName = sheetNames[0];
  }

  tabsEl.innerHTML = "";
  for (var i = 0; i < sheetNames.length; i++) {
    var name = sheetNames[i];
    var btn = document.createElement("button");
    btn.type = "button";
    btn.textContent = name;
    btn.style.cssText =
      "padding:4px 10px;font-size:12px;border:1px solid #ccc;border-radius:4px;cursor:pointer;" +
      (name === activeDataSheetName
        ? "background: var(--primary, #2c3e50); color:white;"
        : "background:#f0f0f0; color:#333;");
    (function (sheetName) {
      btn.addEventListener("click", function () {
        activeDataSheetName = sheetName;
        var searchEl = document.getElementById("dataSheetSearch");
        if (searchEl) searchEl.value = "";
        renderDataSheetTabs();
      });
    })(name);
    tabsEl.appendChild(btn);
  }

  renderDataSheetGrid();
}

function renderDataSheetGrid(filterText) {
  var gridEl = document.getElementById("dataSheetGrid");
  var allRows = (APP.getDataSheets() && APP.getDataSheets()[activeDataSheetName]) || [];

  if (allRows.length === 0) {
    gridEl.innerHTML =
      '<div style="color:#888; font-size:12px;">This sheet has no data.</div>';
    return;
  }

  var term = (filterText || "").trim().toLowerCase();
  var rows = allRows;
  if (term) {
    rows = [allRows[0]].concat(
      allRows.slice(1).filter(function (row) {
        return row.some(function (cell) {
          return String(cell == null ? "" : cell)
            .toLowerCase()
            .indexOf(term) !== -1;
        });
      }),
    );
  }

  if (rows.length <= 1 && term) {
    gridEl.innerHTML =
      '<div style="color:#888; font-size:12px; padding-top:6px;">No matching rows.</div>';
    return;
  }

  var table = document.createElement("table");
  table.style.cssText =
    "border-collapse: collapse; width: max-content; font-size: 11px; line-height: 1.35;";

  for (var r = 0; r < rows.length; r++) {
    var tr = document.createElement("tr");
    var row = rows[r];
    for (var c = 0; c < row.length; c++) {
      var td = document.createElement("td");
      var val = row[c] === null || row[c] === undefined ? "" : String(row[c]);
      td.textContent = val;
      td.style.cssText =
        "border: 1px solid #ddd; padding: 3px 6px; cursor: pointer; white-space: nowrap;" +
        (r === 0 ? " font-weight: bold; background: #f0f0f0;" : "");
      td.addEventListener("mouseenter", function () {
        this.style.background = "#dff0ff";
      });
      td.addEventListener("mouseleave", function () {
        this.style.background =
          this.parentElement.rowIndex === 0 ? "#f0f0f0" : "";
      });
      td.addEventListener("click", function () {
        insertDataSheetValue(this.textContent);
      });
      tr.appendChild(td);
    }
    table.appendChild(tr);
  }

  gridEl.innerHTML = "";
  gridEl.appendChild(table);
}

/* ══════════════════════════════════════
   Saved address book (To, Copy To, and Letter's Appellate Authority)
   ══════════════════════════════════════
   The lists live in browser storage and are shared by all three apps.
   Every change re-reads the saved list first, changes it, then saves it,
   and finds the entry by its title and text (not by position). So an
   address added in one app or tab is never wiped out by another.
   Each app says through APP where it keeps its copy of the lists
   (APP.addressList) and how to reload them and its dropdowns
   (APP.reloadAddresses). */
var ADDRESS_KEYS = {
  address: "ml_addresses",
  to: "ml_addresses",
  copy: "ml_copy_addresses",
  appellate: "ml_appellate_addresses",
};
var ADDRESS_LABELS = {
  address: ["Manage Addresses", "Address"],
  to: ["Manage Addresses", "Address"],
  copy: ["Manage Copy Addresses", "Copy Address"],
  appellate: ["Manage Appellate Authority Addresses", "Appellate Authority Address"],
};

function escapeHtml(s) {
  return String(s == null ? "" : s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}


// type is "address" / "to" / "copy" / "appellate" (or a storage key)
function readAddressList(type) {
  try {
    var list = JSON.parse(localStorage.getItem(ADDRESS_KEYS[type] || type));
    return Array.isArray(list) ? list : [];
  } catch (e) {
    return [];
  }
}

function managerTitle(type) {
  return (ADDRESS_LABELS[type] || ADDRESS_LABELS.address)[0];
}

// The list as this app shows it (same order as its dropdowns)
function managerItems(type) {
  return APP.addressList(type) || [];
}

function updateAddressList(type, change) {
  const items = readAddressList(type);
  change(items);
  try {
    localStorage.setItem(ADDRESS_KEYS[type], JSON.stringify(items));
  } catch (e) {
    showToast("Could not save. Browser storage may be blocked.", "error");
    return false;
  }
  APP.reloadAddresses();
  return true;
}

function openManager(type) {
  currentManager = type;
  APP.reloadAddresses();
  const items = managerItems(type);
  let html = items.length
    ? ""
    : '<p class="addr-empty">No saved addresses yet.</p>';
  items.forEach((item, i) => {
    html += `
      <div class="addr-card">
        <h4>${escapeHtml(item.title)}</h4>
        <pre>${escapeHtml(item.address)}</pre>
        <button type="button" class="btn btn-primary btn-small" onclick="editItem(${i})">Edit</button>
        <button type="button" class="btn btn-danger btn-small" onclick="deleteItem(${i})">Delete</button>
      </div>`;
  });
  html += `<button type="button" class="btn btn-small" onclick="addNewItem()">+ Add New ${(ADDRESS_LABELS[type] || ADDRESS_LABELS.address)[1]}</button>`;
  showModal(managerTitle(type), html);
}

function addNewItem() {
  showAddressForm(-1);
}

function showAddressForm(index) {
  const item = index >= 0 ? managerItems(currentManager)[index] : null;
  const html = `
    <div class="form-group">
      <label for="addrFormTitle">Title</label>
      <input type="text" id="addrFormTitle" value="${escapeHtml(item ? item.title : "")}" placeholder="Short name shown in the dropdown">
    </div>
    <div class="form-group">
      <label for="addrFormAddress">Address (press Enter for a new line)</label>
      <textarea id="addrFormAddress" rows="5">${escapeHtml(item ? item.address : "")}</textarea>
    </div>
    <div style="display: flex; gap: 8px; flex-wrap: wrap;">
      <button type="button" class="btn btn-small" onclick="saveAddressForm(${index})">Save</button>
      <button type="button" class="btn btn-primary btn-small" onclick="openManager(currentManager)">Cancel</button>
    </div>`;
  showModal(
    managerTitle(currentManager) + (item ? " — Edit" : " — Add New"),
    html,
  );
  document.getElementById("addrFormTitle").focus();
}

function saveAddressForm(index) {
  const title = document.getElementById("addrFormTitle").value.trim();
  const address = document.getElementById("addrFormAddress").value.trim();
  if (!title || !address) {
    showToast("Both title and address are required");
    return;
  }
  const old = index >= 0 ? managerItems(currentManager)[index] : null;
  if (
    updateAddressList(currentManager, (items) => {
      const at = old
        ? items.findIndex(
            (x) => x.title === old.title && x.address === old.address,
          )
        : -1;
      if (at !== -1) items[at] = { title, address };
      else items.push({ title, address });
    })
  ) {
    openManager(currentManager);
    showToast(old ? "Address updated" : "Address added");
  }
}

function editItem(index) {
  showAddressForm(index);
}

function deleteItem(index) {
  const item = managerItems(currentManager)[index];
  if (!item || !confirm(`Delete "${item.title}"?`)) return;
  if (
    updateAddressList(currentManager, (items) => {
      const at = items.findIndex(
        (x) => x.title === item.title && x.address === item.address,
      );
      if (at !== -1) items.splice(at, 1);
    })
  ) {
    openManager(currentManager);
    showToast("Address deleted");
  }
}

// Another app or tab changed the address book: refresh the lists and dropdowns here
window.addEventListener("storage", function (e) {
  if (
    e.key === null ||
    e.key === ADDRESS_KEYS.address ||
    e.key === ADDRESS_KEYS.copy ||
    e.key === ADDRESS_KEYS.appellate
  ) {
    APP.reloadAddresses();
  }
});

/* ══════════════════════════════════════
   Body text: paragraphs, numbered points (# ## ###), bullets (*)
   ══════════════════════════════════════ */
// A body line that is already HTML (an inserted table) is passed through.
// Letter/Notice table lines contain "<table"; Proceedings puts any
// substituted HTML at the start of a line (APP.bodyHtmlAtLineStart).
function isEmbeddedHtmlLine(line) {
  return APP.bodyHtmlAtLineStart
    ? line.indexOf("<") === 0
    : line.indexOf("<table") !== -1;
}

function parseBodyIntoBlocks(processedBody) {
  var lines = processedBody.split("\n");
  var blocks = [];
  var current = null;
  var level1 = 0;
  var level2 = 0;
  var level3 = 0;

  function closeCurrent() {
    if (current) blocks.push(current);
    current = null;
  }

  for (var i = 0; i < lines.length; i++) {
    var line = lines[i].trim();

    if (line === "") {
      closeCurrent();
      continue;
    }

    if (isEmbeddedHtmlLine(line)) {
      closeCurrent();
      blocks.push({ type: "table", html: line });
      continue;
    }

    var markerMatch = line.match(/^(###|##|#)\s*(.*)$/);
    if (!markerMatch) {
      markerMatch = line.match(/^(\*)\s+(.*)$/);
    }
    if (markerMatch) {
      closeCurrent();
      var marker = markerMatch[1];
      var text = markerMatch[2];
      var type, label;
      if (marker === "#") {
        level1++;
        level2 = 0;
        level3 = 0;
        type = "num1";
        label = "(" + level1 + ")";
      } else if (marker === "##") {
        level2++;
        level3 = 0;
        type = "num2";
        label = "(" + toLowerLetter(level2) + ")";
      } else if (marker === "###") {
        level3++;
        type = "num3";
        label = "(" + toRomanLower(level3) + ")";
      } else {
        type = "bullet";
        label = "\u2022";
      }
      current = { type: type, label: label, lines: [text] };
      continue;
    }

    if (current) {
      current.lines.push(line);
      continue;
    }

    var noIndent = false;
    var noSpacer = false;
    var plainText = line;
    if (plainText.indexOf("~~~") === 0) {
      noIndent = true;
      noSpacer = true;
      plainText = plainText.substring(3).replace(/^\s+/, "");
    } else if (plainText.indexOf("~~") === 0) {
      noSpacer = true;
      plainText = plainText.substring(2).replace(/^\s+/, "");
    } else if (plainText.indexOf("~") === 0) {
      noIndent = true;
      plainText = plainText.substring(1).replace(/^\s+/, "");
    }

    blocks.push({
      type: "plain",
      lines: [plainText],
      noIndent: noIndent,
      noSpacer: noSpacer,
    });
  }
  closeCurrent();
  return blocks;
}

// Numbered points and bullets are rows of a table without borders (label
// in one column, text in the next), so the second line of a point starts
// under its text. One table for each run of points of the same level: no
// merged cells, so in e-Office the columns can be dragged and rows added.
// e-Office drops the widths of the columns, so the step of each level and
// the gap after the label are hard spaces, which it keeps, in the label's
// own cell; the column is as wide as they make it.
// The styles are on the cells, as the page and e-Office style tables too.
var POINT_LEVEL = { num1: 0, bullet: 0, num2: 1, num3: 2 };
var POINT_STEP = 6; // hard spaces each level is moved in

// longest: the length of the longest label of this level in the whole body,
// so (9) and (10) keep the same column when sub-points come between them
function pointsTableHTML(type, points, longest, cellStyle) {
  var base =
    cellStyle + " text-indent: 0; border: none; padding: 0; vertical-align: top;";

  function spaces(count) {
    return new Array(count + 1).join("&nbsp;");
  }

  return (
    '<table border="0" cellpadding="0" cellspacing="0" style="width: auto; border-collapse: collapse; border: none; border-radius: 0; margin: 0; padding: 0;"><tbody>' +
    points
      .map(function (p) {
        return (
          "<tr>" +
          '<td valign="top" style="' + base + ' text-align: left; white-space: nowrap;">' +
          spaces(POINT_STEP * (1 + POINT_LEVEL[type])) +
          p.label +
          // two spaces, and room for the longest label: a digit is as wide
          // as two spaces, the i of (ii) as one
          spaces(2 + (type === "num3" ? 1 : 2) * (longest - p.label.length)) +
          "</td>" +
          '<td valign="top" style="' + base + '">' + p.html + "</td>" +
          "</tr>"
        );
      })
      .join("") +
    "</tbody></table>"
  );
}

// pointStyle: more style for the cells of the points (the font size of the
// e-Office copy, which a table there may not take from the text around it)
function renderBodyBlocksHTML(blocks, numbered, pStyleBase, pointStyle) {
  var html = "";
  // Proceedings uses <div> blocks, Letter and Notice use <p>
  var tag = APP.bodyBlockTag || "p";
  var plainCounter = 0;
  var isFirstTopLevelBlock = true;
  var longestLabel = {};
  blocks.forEach(function (b) {
    if (b.label) {
      longestLabel[b.type] = Math.max(longestLabel[b.type] || 0, b.label.length);
    }
  });

  function formatLines(lines) {
    return lines
      .map(function (l) {
        return applyInlineFormatting(l);
      })
      .join("<br>");
  }

  function addSpacerIfNeeded() {
    // A literal blank paragraph survives e-Office's paste-cleaning,
    // unlike margin-bottom on <p> tags, which can get stripped.
    // Sized to ~1em (16px) to match the gap e-Office falls back to
    // when it strips a margin declaration entirely.
    if (!isFirstTopLevelBlock) {
      html +=
        "<" +
        tag +
        ' style="margin: 0; padding: 0; font-size: 16px; line-height: 1;">&nbsp;</' +
        tag +
        ">";
    }
    isFirstTopLevelBlock = false;
  }

  var i = 0;
  while (i < blocks.length) {
    var block = blocks[i];

    if (block.type === "table") {
      html += block.html;
      isFirstTopLevelBlock = false;
      i++;
      continue;
    }

    if (block.type === "plain") {
      if (!block.noSpacer) {
        addSpacerIfNeeded();
      } else {
        isFirstTopLevelBlock = false;
      }
      var prefix = "";
      if (numbered) {
        plainCounter++;
        prefix = plainCounter + ". ";
      }
      var extraStyle = block.noIndent ? " text-indent: 0;" : "";
      html +=
        "<" +
        tag +
        ' style="' +
        pStyleBase +
        extraStyle +
        '">' +
        prefix +
        formatLines(block.lines) +
        "</" +
      tag +
      ">";
      i++;
      continue;
    }

    // Points and bullets: consecutive ones follow each other without a
    // blank line, a new table only where the level changes
    addSpacerIfNeeded();
    while (
      i < blocks.length &&
      blocks[i].type !== "plain" &&
      blocks[i].type !== "table"
    ) {
      var pointType = blocks[i].type;
      var points = [];
      while (i < blocks.length && blocks[i].type === pointType) {
        points.push({
          label: blocks[i].label,
          html: formatLines(blocks[i].lines),
        });
        i++;
      }
      html += pointsTableHTML(
        pointType,
        points,
        longestLabel[pointType],
        "text-align: justify; " + pStyleBase + (pointStyle ? " " + pointStyle : ""),
      );
    }
  }

  return html;
}

/* ══════════════════════════════════════
   Tables from Excel (all three apps build the HTML here)
   ══════════════════════════════════════ */
// Table HTML for the preview and the e-Office copy. The outline stops
// e-Office from dropping the outer border. splitAfterRows starts a new
// table (with the header rows repeated) after those row numbers. merges:
// the merged cells, [{ r, c, rs, cs }] (row, column, rows, columns); only
// the text of the first cell of each is shown.
function buildTableHTMLFromData(cellData, splitAfterRows, merges) {
  if (!cellData || cellData.length === 0) return "";
  merges = merges || [];

  var tableOpenTag =
    '<table style="width: 588px; max-width: 588px; table-layout: fixed; border-collapse: collapse; margin: 0 auto; border: 1px solid #000; outline: 1px solid #000; outline-offset: -1px; font-family: mandaram, \'Noto Sans Malayalam\', \'Malayalam Sangam MN\', serif; margin-left: auto; margin-right: auto; display: table;">';
  var tableOpenTagSplit =
    '<table style="width: 588px; max-width: 588px; table-layout: fixed; border-collapse: collapse; margin: 24px auto 0 auto; border: 1px solid #000; outline: 1px solid #000; outline-offset: -1px; font-family: mandaram, \'Noto Sans Malayalam\', \'Malayalam Sangam MN\', serif; margin-left: auto; margin-right: auto; display: table; page-break-before: always;">';
  var splitDividerHTML =
    '<p style="text-align: center; font-weight: bold; margin: 16px 0; font-family: mandaram, \'Noto Sans Malayalam\', \'Malayalam Sangam MN\', serif;">(Table continued)</p>';
  // Proceedings centres the table in a wrapper block
  var cleanedHTML =
    (APP.tableWrapper
      ? '<div style="text-align: center; margin: 20px auto; width: 100%;">'
      : "") + tableOpenTag;

  var splitRows = [];
  if (Array.isArray(splitAfterRows)) {
    for (var s = 0; s < splitAfterRows.length; s++) {
      var n = parseInt(splitAfterRows[s], 10);
      if (n > 0 && splitRows.indexOf(n) === -1) splitRows.push(n);
    }
  } else {
    var singleN = parseInt(splitAfterRows, 10);
    if (singleN > 0) splitRows.push(singleN);
  }
  splitRows.sort(function (a, b) {
    return a - b;
  });
  var numCols = tableColumnCount(cellData);
  var headRows = tableHeaderRows(cellData, merges);
  // a table of 6 or more columns takes the full width of the text (about
  // 640px on the page); the columns are worked out for that and given in
  // percent, so on a narrower page they keep the same proportions
  var fullWidth = numCols >= 6;
  var TOTAL_TABLE_WIDTH = fullWidth ? 640 : 588;
  // smaller text when there are many columns; smaller still (down to
  // 10pt) while the words do not fit their columns
  var pt = numCols >= 7 ? 11 : numCols >= 5 ? 12 : 13;
  var layout = tableColumnWidths(cellData, numCols, TOTAL_TABLE_WIDTH, pt + "pt", merges, headRows);
  while (!layout.fits && pt > 10) {
    pt -= 0.5;
    layout = tableColumnWidths(cellData, numCols, TOTAL_TABLE_WIDTH, pt + "pt", merges, headRows);
  }
  var cellFontSize = pt + "pt";
  var colWidths = layout.widths;
  if (fullWidth) {
    var toFull = function (tag) {
      return tag.replace("width: 588px; max-width: 588px;", "width: 100%; max-width: 100%;");
    };
    cleanedHTML = toFull(cleanedHTML);
    tableOpenTagSplit = toFull(tableOpenTagSplit);
  }

  function widthCss(from, count) {
    var px = 0;
    for (var k = from; k < from + count; k++) px += colWidths[k] || 0;
    return fullWidth ? Math.round((px / TOTAL_TABLE_WIDTH) * 10000) / 100 + "%" : px + "px";
  }

  // Only the cells carry the widths, never a <colgroup>: dragging a column
  // border in e-Office changes the cells, and a <col> would win over them. A
  // fixed table takes its columns from the first row, so when cells are merged
  // across there the table is not fixed and every row counts.
  if (
    merges.some(function (m) {
      return m.r === 0 && m.cs > 1;
    })
  ) {
    cleanedHTML = cleanedHTML.replace("table-layout: fixed", "table-layout: auto");
    tableOpenTagSplit = tableOpenTagSplit.replace("table-layout: fixed", "table-layout: auto");
  }

  // rows from .. to - 1. A merged cell cut by a split goes on in the next
  // table, with its text again.
  function rowsHTML(from, to) {
    var span = {},
      covered = {};
    merges.forEach(function (m) {
      var top = Math.max(m.r, from),
        end = Math.min(m.r + m.rs, to);
      if (top >= end) return;
      for (var r = top; r < end; r++) for (var c = m.c; c < m.c + m.cs; c++) covered[r + "," + c] = true;
      span[top + "," + m.c] = { rs: end - top, cs: m.cs, text: (cellData[m.r] || [])[m.c] };
    });
    var html = "";
    for (var i = from; i < to; i++) {
      var cells = cellData[i];
      if (!cells || cells.length === 0) continue; // an empty row of an older draft
      html += "<tr>";
      for (var j = 0; j < numCols; j++) {
        var s = span[i + "," + j];
        if (!s && covered[i + "," + j]) continue;
        // a long number or code with no spaces wraps inside its cell; the line
        // spacing is set here, or the cells take the wide one of the text
        // around them (or e-Office's)
        var cellStyle =
          "border: 1px solid #000; padding: 2px; line-height: 1.15; text-align: center; vertical-align: middle; word-break: break-word; overflow-wrap: anywhere; width: " +
          widthCss(j, s ? s.cs : 1) +
          ";";
        // Times New Roman first: English letters and numbers come from it (in
        // mandaram they look bold); it has no Malayalam, so Malayalam letters
        // still come from mandaram
        var spanStyle =
          "font-family: " + TABLE_FONT + "; font-size: " + cellFontSize + "; line-height: 1.15;" + (i < headRows ? " font-weight: bold;" : "");
        html +=
          "<td" +
          (s && s.cs > 1 ? ' colspan="' + s.cs + '"' : "") +
          (s && s.rs > 1 ? ' rowspan="' + s.rs + '"' : "") +
          ' style="' +
          cellStyle +
          '"><span style="' +
          spanStyle +
          '">' +
          tableCellHTML(s ? s.text : cells[j]) +
          "</span></td>";
      }
      html += "</tr>";
    }
    return html;
  }

  // a split inside the header rows is left out
  splitRows = splitRows.filter(function (n) {
    return n >= headRows && n < cellData.length;
  });
  var start = 0;
  splitRows.concat(cellData.length).forEach(function (end) {
    cleanedHTML +=
      (start ? "</table>" + splitDividerHTML + tableOpenTagSplit : "") +
      (start ? rowsHTML(0, headRows) : "") +
      rowsHTML(start, end);
    start = end;
  });

  cleanedHTML += "</table>" + (APP.tableWrapper ? "</div>" : "");
  return cleanedHTML;
}

// The text of a cell as HTML, on one line of code: a line break in the cell
// (Alt+Enter in Excel) would cut the table in two when the text of the draft
// is split into paragraphs. < and > show as typed, except simple tags.
function tableCellHTML(value) {
  return (value === null || value === undefined ? "" : String(value).trim())
    .replace(/&(?!(?:[a-z]+|#\d+);)/gi, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/&lt;(\/?(?:b|i|u|strong|em|sup|sub)|br ?\/?)&gt;/gi, "<$1>")
    .replace(/\r\n?|\n/g, "<br>");
}

function tableColumnCount(cellData) {
  var n = 0;
  for (var r = 0; r < cellData.length; r++) n = Math.max(n, (cellData[r] || []).length);
  return n;
}

// How many rows at the top are headings: one, or as many as the merged cells
// show (a title across the table; a heading over two rows, or over two
// columns with their own headings below).
function tableHeaderRows(cellData, merges) {
  var cols = tableColumnCount(cellData);
  var top = 0;
  function startingAt(row) {
    return merges.filter(function (m) {
      return m.r === row && m.rs <= 3;
    });
  }
  function title(m) {
    return m.c === 0 && m.cs >= cols;
  }
  while (cols > 1 && startingAt(top).some(title)) top += startingAt(top).filter(title)[0].rs;
  var here = startingAt(top);
  var rows = here.reduce(function (n, m) {
    return Math.max(n, m.rs);
  }, 1);
  if (rows === 1 && here.length) {
    var below = (cellData[top + 1] || []).filter(function (t) {
      return String(t === null || t === undefined ? "" : t).trim();
    });
    var words = below.length && below.every(function (t) {
      return !/^[\d.,\s₹%\/-]+$/.test(String(t));
    });
    if (words) rows = 2;
  }
  return Math.max(1, Math.min(top + rows, cellData.length));
}

/* The place of a table in the text: [TABLE_1]. Letter and Circular used to
   write {{TABLE_1}}, which older drafts and templates still have. */
function replaceTableTags(text, htmlOf) {
  return String(text).replace(/\[TABLE_(\d+)\]|\{\{TABLE_(\d+)\}\}/g, function (tag, a, b) {
    var html = htmlOf(parseInt(a || b, 10));
    return html === null || html === undefined ? tag : html;
  });
}

function removeTableTag(text, num) {
  var tag = "(?:\\[TABLE_" + num + "\\]|\\{\\{TABLE_" + num + "\\}\\})";
  return String(text)
    .replace(new RegExp("\\n\\n" + tag + "\\n\\n", "g"), "\n\n")
    .replace(new RegExp(tag + "\\n\\n", "g"), "")
    .replace(new RegExp("\\n\\n" + tag, "g"), "")
    .replace(new RegExp(tag, "g"), "");
}

// a table for the text of the draft: its {placeholders} filled, on one line
function bodyTableHTML(cellData, splitAfterRows, merges, fallbackHtml) {
  var built = !!(cellData && cellData.length);
  return mergeSubstitute(currentTableHTML(cellData, splitAfterRows, fallbackHtml, merges)).replace(
    /\r\n?|\n/g,
    built ? "<br>" : " ",
  );
}

// Letter and Circular: the text with its tables ({ TABLE_1: {...} }) in place
function putTablesInBody(text, tables) {
  return replaceTableTags(text, function (num) {
    var t = tables["TABLE_" + num];
    return t ? bodyTableHTML(getTableCellData(t), t.splitAfterRows, t.merges, t.html) : null;
  });
}

// Column widths that suit the text. Each column first gets room for its
// longest word, so a word (Malayalam or English) is not broken in the
// middle. Numbers and codes get less, as they may wrap (an account number
// on two lines). The rest of the width goes to the columns with more text.
// Widths are measured in the table's font.
var TABLE_FONT =
  "'Times New Roman', mandaram, 'Noto Sans Malayalam', 'Malayalam Sangam MN', serif";
var tableMeasureCtx = null;
function tableTextWidth(text, fontSize, bold) {
  try {
    if (!tableMeasureCtx) tableMeasureCtx = document.createElement("canvas").getContext("2d");
    tableMeasureCtx.font = (bold ? "bold " : "") + fontSize + " " + TABLE_FONT;
    return tableMeasureCtx.measureText(text).width;
  } catch (e) {
    return text.length * 8; // no canvas: a rough width
  }
}

function tableColumnWidths(cellData, numCols, total, fontSize, merges, headRows) {
  // a cell merged across columns does not widen any one of them
  var wide = {};
  (merges || []).forEach(function (m) {
    if (m.cs < 2) return;
    for (var r = m.r; r < m.r + m.rs; r++) for (var c = m.c; c < m.c + m.cs; c++) wide[r + "," + c] = true;
  });
  headRows = headRows || 1;
  if (!numCols) return { widths: [], fits: true };
  var PAD = 8; // cell padding and border
  var MIN = Math.min(36, Math.floor(total / numCols));
  // an English word, number or code needs no more than this; it wraps
  var latinCap = Math.max(MIN, Math.floor(total / (numCols + 2)));
  var cap = Math.max(MIN, total / 4); // the most any one word gets
  var need = [], // room for the longest Malayalam word (and a little for codes)
    full = [], // room for the longest word of any kind
    textW = []; // room for the longest entry, up to a third of the table
  for (var c = 0; c < numCols; c++) {
    need.push(MIN);
    full.push(MIN);
    textW.push(MIN);
  }
  for (var r = 0; r < cellData.length; r++) {
    var row = cellData[r] || [];
    for (var k = 0; k < numCols; k++) {
      var t = row[k] === null || row[k] === undefined ? "" : String(row[k]).trim();
      if (!t || wide[r + "," + k]) continue;
      var words = t.split(/\s+/);
      for (var w = 0; w < words.length; w++) {
        // a little spare for a number, so that its last digit does not go to
        // the next line where the page is narrower (e-Office)
        var spare = r >= headRows && /\d/.test(words[w]) ? 6 : 0;
        var ww = Math.min(tableTextWidth(words[w], fontSize, r < headRows) + PAD + spare, cap);
        if (ww > full[k]) full[k] = ww;
        // words stay whole (names, headings); in the rows a number or code
        // (anything with a digit) may wrap
        if (r >= headRows && /\d/.test(words[w])) ww = Math.min(ww, latinCap);
        if (ww > need[k]) need[k] = ww;
      }
      // a heading may wrap, so only the data rows ask for more room
      if (r < headRows) continue;
      var tw = Math.min(tableTextWidth(t, fontSize, false) + PAD, total / 3);
      if (tw > textW[k]) textW[k] = tw;
    }
  }
  var widths = need.slice(),
    used = 0;
  for (var a = 0; a < numCols; a++) used += widths[a];
  var fits = used <= total;
  if (!fits) {
    // too many columns: share out by need (some words will break)
    for (var b = 0; b < numCols; b++) widths[b] = (total * need[b]) / used;
  } else {
    // then, while there is room: short numbers and dates whole, then
    // longer codes whole, then more room for columns with more text
    var levels = [
      function (x) {
        return Math.min(full[x], 140); // up to about a 17-digit number
      },
      function (x) {
        return full[x];
      },
      function (x) {
        return Math.max(full[x], textW[x]);
      },
    ];
    for (var L = 0; L < levels.length && used < total; L++) {
      var want = [],
        sumWant = 0;
      for (var d = 0; d < numCols; d++) {
        want.push(Math.max(0, levels[L](d) - widths[d]));
        sumWant += want[d];
      }
      if (!sumWant) continue;
      var share = Math.min(1, (total - used) / sumWant);
      for (var e = 0; e < numCols; e++) {
        widths[e] += want[e] * share;
        used += want[e] * share;
      }
    }
    // any width left: in proportion, so a narrow column stays narrow
    if (used < total) {
      var grow = total / used;
      for (var g = 0; g < numCols; g++) widths[g] *= grow;
    }
  }
  var out = [],
    sum = 0;
  for (var f = 0; f < numCols; f++) {
    out.push(Math.floor(widths[f]));
    sum += out[f];
  }
  out[numCols - 1] += total - sum; // rounding left-over
  return { widths: out, fits: fits };
}

// A table's HTML built from its cells with the current layout, so a table
// saved in an older draft also gets it. Kept for the same cells and splits.
var tableHtmlCache = {},
  tableHtmlCacheSize = 0;
function currentTableHTML(cellData, splitAfterRows, fallbackHtml, merges) {
  if (!cellData || !cellData.length) return fallbackHtml || "";
  var key = JSON.stringify([cellData, splitAfterRows || [], merges || []]);
  if (tableHtmlCache[key] === undefined) {
    if (tableHtmlCacheSize > 40) {
      tableHtmlCache = {};
      tableHtmlCacheSize = 0;
    }
    tableHtmlCache[key] = buildTableHTMLFromData(cellData, splitAfterRows || [], merges);
    tableHtmlCacheSize++;
  }
  return tableHtmlCache[key];
}

/* Letter and Notice table editor ([TABLE_n] placeholders, data in
   APP.getTables()). Proceedings has its own table system and defines its
   own insertTablePlaceholder, renderEditableTableGrid and applyTableSplit,
   which replace these when its script loads. */
function getTableCellData(tbl) {
  if (!tbl) return null;
  if (tbl.cellData) return tbl.cellData;
  if (tbl.rawHTML) {
    tbl.cellData = extractCellDataFromRawHTML(tbl.rawHTML);
    return tbl.cellData;
  }
  return null;
}

function extractCellDataFromRawHTML(rawHTML) {
  var tempDiv = document.createElement("div");
  tempDiv.innerHTML = rawHTML;

  var table = tempDiv.querySelector("table");
  if (!table) return [];

  var rows = table.querySelectorAll("tr");
  var cellData = [];

  for (var i = 0; i < rows.length; i++) {
    var cells = rows[i].querySelectorAll("td, th");
    if (cells.length === 0) continue;

    var rowData = [];
    for (var j = 0; j < cells.length; j++) {
      var cleanText = cells[j].textContent || cells[j].innerText || "";
      cleanText = cleanText.replace(/style="[^"]*"/g, "");
      cleanText = cleanText.replace(/border:\s*[^;]*;/g, "");
      cleanText = cleanText.replace(/padding:\s*[^;]*;/g, "");
      cleanText = cleanText.replace(/background-color:\s*[^;]*;/g, "");
      cleanText = cleanText.replace(/font-weight:\s*[^;]*;/g, "");
      cleanText = cleanText.replace(/text-align:\s*[^;]*;/g, "");
      cleanText = cleanText.replace(/white-space:\s*[^;]*;/g, "");
      rowData.push(cleanText.trim());
    }
    cellData.push(rowData);
  }

  return cellData;
}

function regenerateTableHTML(tableId) {
  var tbl = APP.getTables()[tableId];
  var cellData = getTableCellData(tbl);
  if (!tbl || !cellData) return;
  tbl.html = buildTableHTMLFromData(cellData, tbl.splitAfterRows || [], tbl.merges);
  APP.refreshPreview();
}

function applyTableSplit(tableId, rowNums) {
  var tbl = APP.getTables()[tableId];
  var cellData = getTableCellData(tbl);
  if (!tbl || !cellData) {
    showToast("Cannot split this table \u2014 original data not found.");
    return;
  }
  tbl.splitAfterRows = rowNums;
  tbl.html = buildTableHTMLFromData(cellData, rowNums, tbl.merges);
  APP.refreshPreview();
  showToast(
    rowNums.length > 0
      ? "Table split after row(s) " + rowNums.join(", ") + "."
      : "Table splits removed.",
  );
}

function insertTablePlaceholder(tableId) {
  var letterBody = document.getElementById("letterBody");
  var cursorPos = letterBody.selectionStart || letterBody.value.length;
  var placeholder = "[" + tableId + "]";
  var before = letterBody.value.substring(0, cursorPos);
  var after = letterBody.value.substring(cursorPos);
  letterBody.value = before + placeholder + after;
  letterBody.focus();
  letterBody.setSelectionRange(
    cursorPos + placeholder.length,
    cursorPos + placeholder.length,
  );
  APP.refreshPreview();
}

// The row of 🗑 buttons above the columns in the table editor. Asks
// before deleting; a table keeps at least one column.
function tableColumnDeleteRow(headers, numCols, onDelete) {
  var tr = document.createElement("tr");
  for (var c = 0; c < numCols; c++) {
    var td = document.createElement("td");
    td.style.cssText = "border: none; padding: 0 2px 2px; text-align: center;";
    var btn = document.createElement("button");
    btn.type = "button";
    btn.textContent = "🗑";
    btn.title = "Delete this column";
    btn.style.cssText =
      "cursor: pointer; background: #fdecea; color: #c0392b; border: 1px solid #f5c6cb; border-radius: 3px; padding: 1px 6px; font-size: 11px;";
    (function (col) {
      btn.addEventListener("click", function () {
        if (numCols <= 1) {
          showToast("Table must have at least one column.");
          return;
        }
        var name = String((headers && headers[col]) || "").trim();
        if (!confirm("Delete the column" + (name ? " “" + name + "”" : " " + (col + 1)) + " from this table?"))
          return;
        onDelete(col);
      });
    })(c);
    td.appendChild(btn);
    tr.appendChild(td);
  }
  tr.appendChild(document.createElement("td")).style.border = "none"; // above the row buttons
  return tr;
}

// Take one row or column out of a table. Its merged cells get smaller; the
// text of a merged cell moves on when its first row or column goes.
function deleteTableRow(cellData, merges, row) {
  shrinkMerges(merges, "r", "rs", row, function (m) {
    if (cellData[row + 1]) cellData[row + 1][m.c] = (cellData[row] || [])[m.c];
  });
  cellData.splice(row, 1);
}

function deleteTableColumn(cellData, merges, col) {
  shrinkMerges(merges, "c", "cs", col, function (m) {
    if (cellData[m.r]) cellData[m.r][col + 1] = cellData[m.r][col];
  });
  for (var r = 0; r < cellData.length; r++) {
    if (cellData[r] && cellData[r].length > col) cellData[r].splice(col, 1);
  }
}

function shrinkMerges(merges, at, size, index, moveText) {
  if (!merges) return;
  for (var i = merges.length - 1; i >= 0; i--) {
    var m = merges[i];
    if (index < m[at]) m[at]--;
    else if (index < m[at] + m[size]) {
      if (index === m[at] && m[size] > 1) moveText(m);
      m[size]--;
      if (m[size] < 1 || m.rs * m.cs < 2) merges.splice(i, 1);
    }
  }
}

// The table editor, in all three apps. table: { cells, merges }, changed in
// place; onChange() after every change.
function drawTableEditor(gridEl, table, onChange) {
  var cells = table.cells;
  var merges = table.merges || [];
  if (!cells || !cells.length) {
    gridEl.innerHTML =
      '<div style="color:#888; font-size:12px;">No editable data found for this table.</div>';
    return;
  }
  function redraw() {
    onChange();
    drawTableEditor(gridEl, table, onChange);
  }

  var cols = tableColumnCount(cells);
  var headRows = tableHeaderRows(cells, merges);
  var first = {},
    covered = {};
  merges.forEach(function (m) {
    first[m.r + "," + m.c] = m;
    for (var r = m.r; r < m.r + m.rs; r++) for (var c = m.c; c < m.c + m.cs; c++) covered[r + "," + c] = true;
  });

  var el = document.createElement("table");
  el.style.cssText = "border-collapse: collapse; width: max-content; font-size: 12px;";
  el.appendChild(
    tableColumnDeleteRow(cells[headRows - 1], cols, function (col) {
      deleteTableColumn(cells, merges, col);
      redraw();
    }),
  );

  cells.forEach(function (row, r) {
    var tr = document.createElement("tr");
    for (var c = 0; c < (row || []).length; c++) {
      var m = first[r + "," + c];
      if (!m && covered[r + "," + c]) continue;
      var td = document.createElement("td");
      td.style.cssText = "border: 1px solid #ddd; padding: 2px;";
      if (m) {
        td.colSpan = m.cs;
        td.rowSpan = m.rs;
      }
      var value = row[c] === null || row[c] === undefined ? "" : String(row[c]);
      // a cell with line breaks needs a box that keeps them
      var lines = value.split("\n").length;
      var input = document.createElement(lines > 1 ? "textarea" : "input");
      if (lines > 1) input.rows = lines;
      else input.type = "text";
      input.value = value;
      input.style.cssText =
        (m && m.cs > 1 ? "width: 100%; min-width: 96px;" : "width: 96px;") +
        " min-height: 0; margin: 0; resize: vertical; padding: 3px 4px; font-size: 12px; border: 1px solid #ccc; border-radius: 3px; box-sizing: border-box;" +
        (r < headRows ? " font-weight: bold;" : "");
      (function (col) {
        input.addEventListener("input", function () {
          row[col] = this.value;
          onChange();
        });
      })(c);
      td.appendChild(input);
      tr.appendChild(td);
    }

    var delTd = document.createElement("td");
    delTd.style.cssText = "border: none; padding: 2px;";
    var delBtn = document.createElement("button");
    delBtn.type = "button";
    delBtn.textContent = "🗑";
    delBtn.title = "Delete row";
    delBtn.style.cssText =
      "cursor: pointer; background: #e74c3c; color: white; border: none; border-radius: 3px; padding: 2px 6px; font-size: 11px;";
    delBtn.addEventListener("click", function () {
      if (cells.length <= 1) {
        showToast("Table must have at least one row.");
        return;
      }
      deleteTableRow(cells, merges, r);
      redraw();
    });
    delTd.appendChild(delBtn);
    tr.appendChild(delTd);
    el.appendChild(tr);
  });

  gridEl.innerHTML = "";
  gridEl.appendChild(el);

  var addRowBtn = document.createElement("button");
  addRowBtn.type = "button";
  addRowBtn.textContent = "+ Add Row";
  addRowBtn.style.cssText =
    "margin-top: 6px; cursor: pointer; background: #2e7d32; color: white; border: none; border-radius: 3px; padding: 4px 10px; font-size: 11px;";
  addRowBtn.addEventListener("click", function () {
    var newRow = [];
    for (var k = 0; k < cols; k++) newRow.push("");
    cells.push(newRow);
    redraw();
  });
  gridEl.appendChild(addRowBtn);
}

// Letter and Circular: what common/exceltables.js needs (APP.excelTables).
// show(): draws the table cards again
function letterExcelTables(show) {
  return {
    add: function (table, name) {
      var tables = APP.getTables();
      var num = 1;
      while (tables["TABLE_" + num]) num++;
      var id = "TABLE_" + num;
      tables[id] = {
        html: buildTableHTMLFromData(table.cells, [], table.merges),
        cellData: table.cells,
        merges: table.merges,
        fileName: name,
        splitAfterRows: [],
      };
      show();
      insertTablePlaceholder(id);
      return "[" + id + "]";
    },
    replace: function (id, table, name) {
      var t = APP.getTables()[id];
      if (!t) return;
      t.cellData = table.cells;
      t.merges = table.merges;
      t.fileName = name;
      delete t.rawHTML; // the cells of an older draft
      show();
      regenerateTableHTML(id);
    },
  };
}

function renderEditableTableGrid(tableId) {
  var gridEl = document.getElementById("tableEditGrid_" + tableId);
  if (!gridEl) return;
  var tbl = APP.getTables()[tableId];
  drawTableEditor(gridEl, { cells: getTableCellData(tbl), merges: tbl && tbl.merges }, function () {
    regenerateTableHTML(tableId);
  });
}

/* ══════════════════════════════════════
   Header & logo settings changed elsewhere
   ══════════════════════════════════════
   The logo, header image and header choice are set on the home page. If
   they change while an app is open (another tab), or the app page comes
   back from the browser's Back/Forward cache, redraw the preview so it
   shows the current setting. */
(function () {
  var KEYS = ["officeHeader", "officeHeaderEn", "officeHeaderProc", "officeHeaderProcEn"].concat(SLOGAN_KEYS);
  LOGO_SLOTS.forEach(function (s) {
    KEYS.push(s.key, s.key + "Pos", s.key + "Size");
  });
  function redraw() {
    if (typeof APP === "undefined" || !APP.refreshPreview) return;
    try {
      APP.refreshPreview();
    } catch (e) {}
  }
  window.addEventListener("storage", function (e) {
    if (
      e.key === null ||
      KEYS.indexOf(e.key) !== -1 ||
      (typeof APP !== "undefined" && e.key === "headerMode_" + APP.key)
    ) {
      redraw();
    }
  });
  window.addEventListener("pageshow", function (e) {
    if (e.persisted) redraw();
  });
})();

/* ══════════════════════════════════════
   Special characters (under the Formatting Guide)
   ══════════════════════════════════════
   Characters that are not on the keyboard. Click into a field first,
   then a character: it goes in at the cursor. More can be added to
   SPECIAL_CHARS later. */
var SPECIAL_CHARS = [
  ["₹", "Rupee sign"],
  ["½", "One half"],
  ["¼", "One quarter"],
  ["¾", "Three quarters"],
  ["⅓", "One third"],
  ["⅔", "Two thirds"],
];

function addSpecialCharsPanel() {
  var guideBody = document.getElementById("body-formattingGuide");
  var guide = guideBody && guideBody.parentElement;
  if (!guide || document.getElementById("specialChars")) return;
  var box = document.createElement("div");
  box.id = "specialChars";
  box.className = "special-chars";
  box.setAttribute("role", "group");
  box.setAttribute("aria-label", "Special characters");
  box.style.cssText =
    "display: flex; flex-wrap: wrap; align-items: center; gap: 4px; margin: -4px 0 10px; font-size: 12px; color: #555;";
  var label = document.createElement("span");
  label.textContent = "Special characters:";
  label.style.cssText = "font-weight: 600; margin-right: 2px;";
  box.appendChild(label);
  SPECIAL_CHARS.forEach(function (c) {
    var b = document.createElement("button");
    b.type = "button";
    b.textContent = c[0];
    b.title = c[1] + " — click into a field, then click to insert";
    b.setAttribute("aria-label", c[1]);
    b.style.cssText =
      "min-width: 30px; padding: 2px 7px; font-size: 15px; line-height: 1.3; cursor: pointer; background: white; color: #2c3e50; border: 1px solid #cfd8dc; border-radius: 5px;";
    // keep the cursor where it is in the field
    b.addEventListener("mousedown", function (e) {
      e.preventDefault();
    });
    b.addEventListener("click", function () {
      insertValueAtCursor(typeof lastFocusedField !== "undefined" ? lastFocusedField : null, c[0]);
    });
    box.appendChild(b);
  });
  guide.parentNode.insertBefore(box, guide.nextSibling);
}

if (document.readyState === "loading") {
  document.addEventListener("DOMContentLoaded", addSpecialCharsPanel);
} else {
  addSpecialCharsPanel();
}

/* ══════════════════════════════════════
   Header image maker
   ══════════════════════════════════════
   Settings → Header & Logo → "Make from logos & text" loads Letter or
   Proceedings with ?makeHeader=1 (&lang=en for the English one) in a hidden
   frame. The app draws its
   "logo with text" header (ഭരണഭാഷ line, logos, office name, address)
   three times larger than on the page, trims the white border so the
   picture has no margin of its own, and posts the PNG to the home page. */
var LAST_HEADER_TEXT = null;

// Called by the app each time it draws the preview.
function rememberHeaderText(html) {
  LAST_HEADER_TEXT = html;
}

function headerHtmlForImage() {
  // In the picture the bottom line sits close under the address.
  var text = (LAST_HEADER_TEXT || "").replace(
    /(<hr[^>]*?)margin:\s*[^;"]+/i,
    "$1margin: 6px 0 0",
  );
  return withOfficeSlogan(buildHeaderWithLogo(text, "0px", "center", true));
}

// Crop away the white (or nearly white) rows and columns around the picture.
function trimCanvas(canvas) {
  var w = canvas.width,
    h = canvas.height;
  var data = canvas.getContext("2d").getImageData(0, 0, w, h).data;
  var top = h,
    left = w,
    right = -1,
    bottom = -1;
  for (var y = 0; y < h; y++) {
    for (var x = 0; x < w; x++) {
      var i = (y * w + x) * 4;
      if (Math.min(data[i], data[i + 1], data[i + 2]) < 235) {
        if (y < top) top = y;
        if (y > bottom) bottom = y;
        if (x < left) left = x;
        if (x > right) right = x;
      }
    }
  }
  if (right < 0) return canvas;
  var out = document.createElement("canvas");
  out.width = right - left + 1;
  out.height = bottom - top + 1;
  var ctx = out.getContext("2d");
  ctx.fillStyle = "#fff";
  ctx.fillRect(0, 0, out.width, out.height);
  ctx.drawImage(canvas, -left, -top);
  return out;
}

function renderHtmlToPng(html, cssWidth, scale, font) {
  // Measure on a blank page: the picture is drawn without this page's
  // style sheet, so the size must be taken without it too.
  var frame = document.createElement("iframe");
  frame.style.cssText =
    "position:absolute;left:-20000px;top:0;border:0;height:2000px;width:" +
    (cssWidth + 40) +
    "px;";
  document.body.appendChild(frame);
  var doc = frame.contentDocument;
  // A mandaram copy loaded from a file (common/mlfont.js) goes into the
  // picture itself, so it is drawn in mandaram on any computer.
  var fontData = typeof MLFont !== "undefined" ? MLFont.dataUrl() : null;
  var fontCss = fontData
    ? "@font-face{font-family:mandaram;src:url(" + fontData + ");}"
    : "";
  doc.open();
  doc.write(
    '<!DOCTYPE html><html><head><style>' +
      fontCss +
      '</style></head><body style="margin:0"></body></html>',
  );
  doc.close();
  var box = doc.createElement("div");
  box.style.cssText =
    "width:" +
    cssWidth +
    "px;background:#fff;color:#000;display:flow-root;font-size:13pt;font-family:" +
    font +
    ";";
  box.innerHTML = (fontCss ? "<style>" + fontCss + "</style>" : "") + html;
  doc.body.appendChild(box);
  var waits = Array.prototype.map.call(box.querySelectorAll("img"), function (i) {
    return i.decode ? i.decode().catch(function () {}) : null;
  });
  if (fontData && doc.fonts) {
    waits.push(
      doc.fonts
        .load("13pt mandaram", "മലയാളം")
        .then(function () {
          return doc.fonts.ready;
        })
        .catch(function () {}),
    );
  }
  return Promise.all(waits).then(function () {
    // A little room below; the white is trimmed off afterwards.
    var h = Math.ceil(box.getBoundingClientRect().height) + 20;
    var xhtml = new XMLSerializer().serializeToString(box);
    document.body.removeChild(frame);
    var svg =
      '<svg xmlns="http://www.w3.org/2000/svg" width="' +
      cssWidth * scale +
      '" height="' +
      h * scale +
      '" viewBox="0 0 ' +
      cssWidth +
      " " +
      h +
      '"><foreignObject x="0" y="0" width="' +
      cssWidth +
      '" height="' +
      h +
      '">' +
      xhtml +
      "</foreignObject></svg>";
    return new Promise(function (resolve, reject) {
      var img = new Image();
      img.onload = function () {
        try {
          var c = document.createElement("canvas");
          c.width = cssWidth * scale;
          c.height = h * scale;
          var ctx = c.getContext("2d");
          ctx.fillStyle = "#fff";
          ctx.fillRect(0, 0, c.width, c.height);
          ctx.drawImage(img, 0, 0, c.width, c.height);
          resolve(trimCanvas(c).toDataURL("image/png"));
        } catch (e) {
          reject(e);
        }
      };
      img.onerror = function () {
        reject(new Error("The header could not be drawn."));
      };
      img.src = "data:image/svg+xml;charset=utf-8," + encodeURIComponent(svg);
    });
  });
}

(function () {
  if (!/[?&]makeHeader=1(&|$)/.test(location.search)) return;
  function post(msg) {
    msg.type = "headerImage";
    try {
      parent.postMessage(msg, "*");
    } catch (e) {}
  }
  function attempt(n) {
    if (LAST_HEADER_TEXT === null) {
      if (n > 60) {
        post({ ok: false, error: "The app did not draw its header." });
        return;
      }
      setTimeout(function () {
        attempt(n + 1);
      }, 100);
      return;
    }
    if (/[?&]lang=en(&|$)/.test(location.search) && currentLang !== "en") setLanguage("en");
    (document.fonts ? document.fonts.ready : Promise.resolve())
      .then(function () {
        // Page text is about 640px wide; three times that prints sharply.
        return renderHtmlToPng(headerHtmlForImage(), 640, 3, labels[currentLang].font);
      })
      .then(
        function (png) {
          post({ ok: true, app: APP.key, png: png });
        },
        function (e) {
          post({ ok: false, error: String((e && e.message) || e) });
        },
      );
  }
  window.addEventListener("load", function () {
    attempt(0);
  });
})();
